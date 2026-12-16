"""Pure-stdlib OOXML (.xlsx) reader and writer with zero external dependencies.

Generates desktop Microsoft Excel and LibreOffice Calc compatible workbooks:
- Shared strings table (xl/sharedStrings.xml)
- Styled headers, editable yellow vs read-only gray fills, custom number formats
- Frozen panes, column widths, row heights
- Excel Tables with non-overlapping AutoFilters (never duplicated on worksheet)
- Data validations (inline lists, named-range dropdowns, whole/decimal bounds)
- Conditional formatting with both fgColor and bgColor on solid differential fills
- veryHidden metadata sheets (_baseline, _choices) and workbook definedNames
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re
from typing import Any
from xml.sax.saxutils import escape as _xml_escape
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
STRICT_MAIN_NS = "http://purl.oclc.org/ooxml/spreadsheetml/main"
REL_OFFICE_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
STRICT_REL_OFFICE_NS = "http://purl.oclc.org/ooxml/officeDocument/relationships"
REL_PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

_COORD_RE = re.compile(r"^([A-Za-z]+)(\d+)$")


class XlsxError(ValueError):
    """Raised when an XLSX file is malformed or cannot be parsed."""


def col_index_to_letter(index: int) -> str:
    """Convert 1-based column index to Excel column letters (1 -> A, 27 -> AA)."""
    if index < 1:
        raise ValueError(f"Column index must be >= 1, got {index}")
    chars: list[str] = []
    n = index
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def col_letter_to_index(letters: str) -> int:
    """Convert Excel column letters to 1-based column index (A -> 1, AA -> 27)."""
    total = 0
    for ch in letters.upper():
        if not ("A" <= ch <= "Z"):
            raise XlsxError(f"Invalid column letters: {letters!r}")
        total = total * 26 + (ord(ch) - ord("A") + 1)
    return total


def cell_ref(row: int, col: int) -> str:
    return f"{col_index_to_letter(col)}{row}"


def parse_cell_ref(coord: str) -> tuple[int, int]:
    match = _COORD_RE.match(coord.strip())
    if not match:
        raise XlsxError(f"Invalid cell coordinate: {coord!r}")
    return int(match.group(2)), col_letter_to_index(match.group(1))


def xml_attr(value: str) -> str:
    return _xml_escape(value, {'"': "&quot;", "'": "&apos;"})


def xml_text(value: str) -> str:
    # Strip illegal XML 1.0 control characters except tab, LF, CR.
    cleaned = "".join(
        ch for ch in value
        if ch in ("\t", "\n", "\r") or ord(ch) >= 0x20
    )
    return _xml_escape(cleaned)


def _needs_space_preserve(text: str) -> bool:
    return bool(text) and (text[0].isspace() or text[-1].isspace() or "\n" in text or "  " in text)


@dataclass
class XlsxCell:
    value: Any = None
    style: str = "default"
    formula: str | None = None


@dataclass
class XlsxValidation:
    val_type: str  # "list", "whole", "decimal"
    sqref: str
    formula1: str
    formula2: str | None = None
    operator: str | None = None  # "between"
    allow_blank: bool = True
    error_title: str = "Invalid Value"
    error_message: str = "Please enter a valid value or pick from the dropdown."


@dataclass
class XlsxConditionalFormat:
    sqref: str
    operator: str  # e.g. "lessThanOrEqual"
    formula: str   # e.g. "0"
    dxf_id: int = 0


@dataclass
class XlsxSheet:
    title: str
    state: str = "visible"  # "visible", "hidden", "veryHidden"
    show_gridlines: bool = True
    freeze_row: int = 0  # 1-based first unfrozen row (e.g., 2 freezes row 1)
    freeze_col: int = 0  # 1-based first unfrozen col (e.g., 2 freezes col A)
    use_table: bool = False
    table_name: str = ""
    col_widths: dict[int, float] = field(default_factory=dict)
    row_heights: dict[int, float] = field(default_factory=dict)
    cells: dict[tuple[int, int], XlsxCell] = field(default_factory=dict)
    validations: list[XlsxValidation] = field(default_factory=list)
    conditional_formats: list[XlsxConditionalFormat] = field(default_factory=list)
    _max_row: int = 0
    _max_col: int = 0

    @property
    def max_row(self) -> int:
        return self._max_row

    @property
    def max_col(self) -> int:
        return self._max_col

    def set_cell(
        self,
        row: int,
        col: int,
        value: Any = None,
        *,
        style: str = "default",
        formula: str | None = None,
    ) -> None:
        self.cells[(row, col)] = XlsxCell(value=value, style=style, formula=formula)
        if row > self._max_row:
            self._max_row = row
        if col > self._max_col:
            self._max_col = col

    def append_row(self, values: list[Any], *, style: str = "default") -> int:
        row_idx = self._max_row + 1
        for col_idx, val in enumerate(values, 1):
            self.set_cell(row_idx, col_idx, val, style=style)
        return row_idx

    def set_col_width(self, col: int, width: float) -> None:
        self.col_widths[col] = width

    def set_row_height(self, row: int, height: float) -> None:
        self.row_heights[row] = height

    def dimensions(self) -> str:
        if self._max_row == 0 or self._max_col == 0:
            return "A1"
        return f"A1:{cell_ref(self._max_row, self._max_col)}"


class XlsxWriterWorkbook:
    """In-memory OOXML workbook builder serialized purely with stdlib zipfile."""

    def __init__(self) -> None:
        self.sheets: list[XlsxSheet] = []
        self.defined_names: list[tuple[str, str]] = []
        self._shared_strings: list[str] = []
        self._shared_index: dict[str, int] = {}
        self._custom_num_fmts: dict[str, int] = {}
        self._next_num_fmt_id = 164
        self._style_defs: list[dict[str, Any]] = []
        self._style_ids: dict[str, int] = {}
        self._init_default_styles()

    def _register_num_fmt(self, fmt_code: str) -> int:
        builtin = {
            "General": 0,
            "0": 1,
            "0.00": 2,
            "#,##0": 3,
            "#,##0.00": 4,
        }
        if fmt_code in builtin:
            return builtin[fmt_code]
        if fmt_code not in self._custom_num_fmts:
            self._custom_num_fmts[fmt_code] = self._next_num_fmt_id
            self._next_num_fmt_id += 1
        return self._custom_num_fmts[fmt_code]

    def register_style(
        self,
        name: str,
        *,
        font_id: int = 0,
        fill_id: int = 0,
        border_id: int = 0,
        num_fmt: str = "General",
        horizontal: str = "",
        vertical: str = "center",
        wrap_text: bool = False,
    ) -> int:
        if name in self._style_ids:
            return self._style_ids[name]
        idx = len(self._style_defs)
        self._style_defs.append({
            "font_id": font_id,
            "fill_id": fill_id,
            "border_id": border_id,
            "num_fmt_id": self._register_num_fmt(num_fmt),
            "horizontal": horizontal,
            "vertical": vertical,
            "wrap_text": wrap_text,
        })
        self._style_ids[name] = idx
        return idx

    def _init_default_styles(self) -> None:
        # Fonts:
        # 0: Regular dark (#1F2937), size 11
        # 1: Bold white (#FFFFFF), size 11 (headers)
        # 2: Bold white (#FFFFFF), size 13 (guide title)
        # 3: Slate (#44546A), size 11 (read-only / reference)
        # 4: Bold slate (#334155), size 11 (guide keys / matrix subheader)
        # Fills:
        # 0: none (Excel required)
        # 1: gray125 (Excel required)
        # 2: Navy (#17365D) header fill
        # 3: Soft gray (#EDF0F5) read-only/reference fill
        # 4: Soft yellow (#FFF2CC) editable fill
        # Borders:
        # 0: none
        # 1: thin subtle grid border (#D1D5DB)
        # 2: header bottom border (#0F2744)
        self.register_style("default", font_id=0, fill_id=0, border_id=0, vertical="center")
        self.register_style("header", font_id=1, fill_id=2, border_id=2, horizontal="left", vertical="center", wrap_text=True)
        self.register_style("header_center", font_id=1, fill_id=2, border_id=2, horizontal="center", vertical="center", wrap_text=True)
        self.register_style("title", font_id=2, fill_id=2, border_id=2, horizontal="left", vertical="center", wrap_text=True)
        self.register_style("guide_key", font_id=4, fill_id=3, border_id=1, horizontal="left", vertical="center", wrap_text=True)
        self.register_style("guide_val", font_id=0, fill_id=0, border_id=1, horizontal="left", vertical="center", wrap_text=True)
        self.register_style("readonly", font_id=3, fill_id=3, border_id=1, horizontal="left", vertical="center", wrap_text=False)
        self.register_style("readonly_wrap", font_id=3, fill_id=3, border_id=1, horizontal="left", vertical="center", wrap_text=True)
        self.register_style("readonly_int", font_id=3, fill_id=3, border_id=1, num_fmt="#,##0", horizontal="right", vertical="center")
        self.register_style("readonly_float", font_id=3, fill_id=3, border_id=1, num_fmt="0.00", horizontal="right", vertical="center")
        self.register_style("readonly_bold", font_id=4, fill_id=3, border_id=1, horizontal="center", vertical="center", wrap_text=True)
        self.register_style("edit_text", font_id=0, fill_id=4, border_id=1, horizontal="left", vertical="center", wrap_text=True)
        self.register_style("edit_id", font_id=0, fill_id=4, border_id=1, horizontal="left", vertical="center", wrap_text=False)
        self.register_style("edit_int", font_id=0, fill_id=4, border_id=1, num_fmt="#,##0", horizontal="right", vertical="center")
        self.register_style("edit_float", font_id=0, fill_id=4, border_id=1, num_fmt="0.##", horizontal="right", vertical="center")
        self.register_style("edit_center", font_id=0, fill_id=4, border_id=1, horizontal="center", vertical="center")

    def add_sheet(self, title: str, **kwargs: Any) -> XlsxSheet:
        sheet = XlsxSheet(title=title, **kwargs)
        self.sheets.append(sheet)
        return sheet

    def add_defined_name(self, name: str, formula: str) -> None:
        self.defined_names.append((name, formula))

    def _intern_string(self, text: str) -> int:
        idx = self._shared_index.get(text)
        if idx is None:
            idx = len(self._shared_strings)
            self._shared_strings.append(text)
            self._shared_index[text] = idx
        return idx

    def save(self, destination: Path) -> None:
        destination.parent.mkdir(parents=True, exist_ok=True)
        # Pre-register custom styles and build worksheet/table XMLs so shared strings are complete.
        sheet_xmls: list[str] = []
        sheet_rels: dict[int, str] = {}
        table_xmls: list[tuple[int, str]] = []
        next_table_id = 1

        for sheet_idx, sheet in enumerate(self.sheets, 1):
            table_id: int | None = None
            if sheet.use_table and sheet.max_row >= 2 and sheet.max_col >= 1:
                table_id = next_table_id
                next_table_id += 1
                table_xmls.append((table_id, self._build_table_xml(sheet, table_id)))
                sheet_rels[sheet_idx] = self._build_sheet_rels_xml(table_id)
            sheet_xmls.append(self._build_sheet_xml(sheet, sheet_idx, table_id))

        with ZipFile(destination, "w", compression=ZIP_DEFLATED) as archive:
            archive.writestr("[Content_Types].xml", self._build_content_types(len(self.sheets), len(table_xmls)))
            archive.writestr("_rels/.rels", self._build_root_rels())
            archive.writestr("xl/workbook.xml", self._build_workbook_xml())
            archive.writestr("xl/_rels/workbook.xml.rels", self._build_workbook_rels(len(self.sheets)))
            archive.writestr("xl/styles.xml", self._build_styles_xml())
            archive.writestr("xl/sharedStrings.xml", self._build_shared_strings_xml())
            for sheet_idx, xml_str in enumerate(sheet_xmls, 1):
                archive.writestr(f"xl/worksheets/sheet{sheet_idx}.xml", xml_str)
            for sheet_idx, rel_xml in sheet_rels.items():
                archive.writestr(f"xl/worksheets/_rels/sheet{sheet_idx}.xml.rels", rel_xml)
            for table_id, tbl_xml in table_xmls:
                archive.writestr(f"xl/tables/table{table_id}.xml", tbl_xml)

    def _build_content_types(self, sheet_count: int, table_count: int) -> str:
        overrides = [
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
            '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
        ]
        for i in range(1, sheet_count + 1):
            overrides.append(
                f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
        for i in range(1, table_count + 1):
            overrides.append(
                f'<Override PartName="/xl/tables/table{i}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'
            )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            + "".join(overrides)
            + "</Types>"
        )

    def _build_root_rels(self) -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{REL_PKG_NS}">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/>'
            "</Relationships>"
        )

    def _build_workbook_rels(self, sheet_count: int) -> str:
        rels: list[str] = []
        for i in range(1, sheet_count + 1):
            rels.append(
                f'<Relationship Id="rId{i}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                f'Target="worksheets/sheet{i}.xml"/>'
            )
        style_rid = sheet_count + 1
        ss_rid = sheet_count + 2
        rels.append(
            f'<Relationship Id="rId{style_rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
            'Target="styles.xml"/>'
        )
        rels.append(
            f'<Relationship Id="rId{ss_rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" '
            'Target="sharedStrings.xml"/>'
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{REL_PKG_NS}">'
            + "".join(rels)
            + "</Relationships>"
        )

    def _build_workbook_xml(self) -> str:
        sheet_nodes: list[str] = []
        for i, sheet in enumerate(self.sheets, 1):
            state_attr = f' state="{xml_attr(sheet.state)}"' if sheet.state != "visible" else ""
            sheet_nodes.append(
                f'<sheet name="{xml_attr(sheet.title)}" sheetId="{i}"{state_attr} r:id="rId{i}"/>'
            )
        defined_xml = ""
        if self.defined_names:
            items = [
                f'<definedName name="{xml_attr(name)}">{xml_text(formula)}</definedName>'
                for name, formula in self.defined_names
            ]
            defined_xml = "<definedNames>" + "".join(items) + "</definedNames>"
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<workbook xmlns="{MAIN_NS}" xmlns:r="{REL_OFFICE_NS}">'
            '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="22000" windowHeight="14000"/></bookViews>'
            "<sheets>" + "".join(sheet_nodes) + "</sheets>"
            + defined_xml
            + "</workbook>"
        )

    def _build_styles_xml(self) -> str:
        num_fmts_xml = ""
        if self._custom_num_fmts:
            entries = [
                f'<numFmt numFmtId="{fmt_id}" formatCode="{xml_attr(code)}"/>'
                for code, fmt_id in sorted(self._custom_num_fmts.items(), key=lambda pair: pair[1])
            ]
            num_fmts_xml = f'<numFmts count="{len(entries)}">' + "".join(entries) + "</numFmts>"

        fonts_xml = (
            '<fonts count="5">'
            '<font><sz val="11"/><color rgb="FF1F2937"/><name val="Calibri"/></font>'
            '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
            '<font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
            '<font><sz val="11"/><color rgb="FF44546A"/><name val="Calibri"/></font>'
            '<font><b/><sz val="11"/><color rgb="FF334155"/><name val="Calibri"/></font>'
            "</fonts>"
        )

        # First two fills are mandated by Excel OOXML spec (none + gray125).
        fills_xml = (
            '<fills count="5">'
            '<fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FF17365D"/><bgColor indexed="64"/></patternFill></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FFEDF0F5"/><bgColor indexed="64"/></patternFill></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>'
            "</fills>"
        )

        borders_xml = (
            '<borders count="3">'
            "<border><left/><right/><top/><bottom/><diagonal/></border>"
            '<border>'
            '<left style="thin"><color rgb="FFD1D5DB"/></left>'
            '<right style="thin"><color rgb="FFD1D5DB"/></right>'
            '<top style="thin"><color rgb="FFD1D5DB"/></top>'
            '<bottom style="thin"><color rgb="FFD1D5DB"/></bottom>'
            "<diagonal/>"
            "</border>"
            '<border>'
            '<left/><right/><top/>'
            '<bottom style="medium"><color rgb="FF0F2744"/></bottom>'
            "<diagonal/>"
            "</border>"
            "</borders>"
        )

        xfs: list[str] = []
        for sdef in self._style_defs:
            align_attrs: list[str] = []
            if sdef["horizontal"]:
                align_attrs.append(f'horizontal="{sdef["horizontal"]}"')
            if sdef["vertical"]:
                align_attrs.append(f'vertical="{sdef["vertical"]}"')
            if sdef["wrap_text"]:
                align_attrs.append('wrapText="1"')
            align_xml = f'<alignment {" ".join(align_attrs)}/>' if align_attrs else ""
            apply_align = ' applyAlignment="1"' if align_xml else ""
            apply_num = ' applyNumberFormat="1"' if sdef["num_fmt_id"] != 0 else ""
            apply_font = ' applyFont="1"' if sdef["font_id"] != 0 else ""
            apply_fill = ' applyFill="1"' if sdef["fill_id"] != 0 else ""
            apply_border = ' applyBorder="1"' if sdef["border_id"] != 0 else ""
            xfs.append(
                f'<xf numFmtId="{sdef["num_fmt_id"]}" fontId="{sdef["font_id"]}" '
                f'fillId="{sdef["fill_id"]}" borderId="{sdef["border_id"]}" xfId="0"'
                f'{apply_num}{apply_font}{apply_fill}{apply_border}{apply_align}>'
                f"{align_xml}</xf>"
            )

        # Differential formatting (dxfId=0): muted gray disabled cells in matrices.
        # Desktop Excel requires BOTH fgColor and bgColor on solid differential fills.
        dxfs_xml = (
            '<dxfs count="1">'
            "<dxf>"
            '<font><i/><color rgb="FF7F7F7F"/></font>'
            '<fill><patternFill patternType="solid">'
            '<fgColor rgb="FFE7E6E6"/><bgColor rgb="FFE7E6E6"/>'
            "</patternFill></fill>"
            "</dxf>"
            "</dxfs>"
        )

        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<styleSheet xmlns="{MAIN_NS}">'
            + num_fmts_xml
            + fonts_xml
            + fills_xml
            + borders_xml
            + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            + f'<cellXfs count="{len(xfs)}">' + "".join(xfs) + "</cellXfs>"
            + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            + dxfs_xml
            + "</styleSheet>"
        )

    def _build_shared_strings_xml(self) -> str:
        items: list[str] = []
        for text in self._shared_strings:
            preserve = ' xml:space="preserve"' if _needs_space_preserve(text) else ""
            items.append(f"<si><t{preserve}>{xml_text(text)}</t></si>")
        count = len(self._shared_strings)
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<sst xmlns="{MAIN_NS}" count="{count}" uniqueCount="{count}">'
            + "".join(items)
            + "</sst>"
        )

    def _build_sheet_rels_xml(self, table_id: int) -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{REL_PKG_NS}">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" '
            f'Target="../tables/table{table_id}.xml"/>'
            "</Relationships>"
        )

    def _build_table_xml(self, sheet: XlsxSheet, table_id: int) -> str:
        safe_name = re.sub(r"[^A-Za-z0-9_]", "_", sheet.table_name or f"Sheet{table_id}")
        if not safe_name or not (safe_name[0].isalpha() or safe_name[0] == "_"):
            safe_name = f"T_{safe_name}"
        display_name = f"{safe_name}_{table_id}"
        ref = sheet.dimensions()

        seen_headers: dict[str, int] = {}
        columns_xml: list[str] = []
        for col in range(1, sheet.max_col + 1):
            cell = sheet.cells.get((1, col))
            raw_name = str(cell.value) if (cell and cell.value not in (None, "")) else f"Column{col}"
            count = seen_headers.get(raw_name, 0) + 1
            seen_headers[raw_name] = count
            col_name = raw_name if count == 1 else f"{raw_name} ({count})"
            columns_xml.append(f'<tableColumn id="{col}" name="{xml_attr(col_name)}"/>')

        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<table xmlns="{MAIN_NS}" id="{table_id}" name="{xml_attr(display_name)}" '
            f'displayName="{xml_attr(display_name)}" ref="{ref}" totalsRowShown="0">'
            f'<autoFilter ref="{ref}"/>'
            f'<tableColumns count="{sheet.max_col}">' + "".join(columns_xml) + "</tableColumns>"
            '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" '
            'showRowStripes="0" showColumnStripes="0"/>'
            "</table>"
        )

    def _build_sheet_xml(self, sheet: XlsxSheet, sheet_idx: int, table_id: int | None) -> str:
        parts: list[str] = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            f'<worksheet xmlns="{MAIN_NS}" xmlns:r="{REL_OFFICE_NS}">',
            f'<dimension ref="{sheet.dimensions()}"/>',
        ]

        # sheetViews (ECMA-376 child #3)
        grid_attr = ' showGridLines="0"' if not sheet.show_gridlines else ""
        tab_sel = ' tabSelected="1"' if sheet_idx == 1 else ""
        pane_xml = ""
        if sheet.freeze_row > 1 or sheet.freeze_col > 1:
            x_split = max(0, sheet.freeze_col - 1)
            y_split = max(0, sheet.freeze_row - 1)
            top_left = cell_ref(max(1, sheet.freeze_row), max(1, sheet.freeze_col))
            if x_split > 0 and y_split > 0:
                active_pane = "bottomRight"
            elif y_split > 0:
                active_pane = "bottomLeft"
            else:
                active_pane = "topRight"
            split_attrs = []
            if x_split > 0:
                split_attrs.append(f'xSplit="{x_split}"')
            if y_split > 0:
                split_attrs.append(f'ySplit="{y_split}"')
            pane_xml = (
                f'<pane {" ".join(split_attrs)} topLeftCell="{top_left}" '
                f'activePane="{active_pane}" state="frozen"/>'
                f'<selection pane="{active_pane}" activeCell="{top_left}" sqref="{top_left}"/>'
            )
        parts.append(f'<sheetViews><sheetView{tab_sel}{grid_attr} workbookViewId="0">{pane_xml}</sheetView></sheetViews>')
        parts.append('<sheetFormatPr defaultRowHeight="22"/>')

        # cols (ECMA-376 child #5)
        if sheet.col_widths:
            col_nodes = [
                f'<col min="{col}" max="{col}" width="{width:.2f}" customWidth="1"/>'
                for col, width in sorted(sheet.col_widths.items())
            ]
            parts.append("<cols>" + "".join(col_nodes) + "</cols>")

        # sheetData (ECMA-376 child #6)
        rows_by_idx: dict[int, list[tuple[int, XlsxCell]]] = {}
        for (row_idx, col_idx), cell in sheet.cells.items():
            rows_by_idx.setdefault(row_idx, []).append((col_idx, cell))

        row_xmls: list[str] = []
        for row_idx in sorted(rows_by_idx):
            height = sheet.row_heights.get(row_idx)
            ht_attr = f' ht="{height:.1f}" customHeight="1"' if height is not None else ""
            cell_xmls: list[str] = []
            for col_idx, cell in sorted(rows_by_idx[row_idx], key=lambda item: item[0]):
                coord = cell_ref(row_idx, col_idx)
                style_idx = self._style_ids.get(cell.style, 0)
                s_attr = f' s="{style_idx}"' if style_idx != 0 else ""
                if cell.formula is not None:
                    expr = cell.formula[1:] if cell.formula.startswith("=") else cell.formula
                    cell_xmls.append(f'<c r="{coord}"{s_attr}><f>{xml_text(expr)}</f></c>')
                elif cell.value is None:
                    if s_attr:
                        cell_xmls.append(f'<c r="{coord}"{s_attr}/>')
                elif isinstance(cell.value, bool):
                    cell_xmls.append(f'<c r="{coord}"{s_attr} t="b"><v>{1 if cell.value else 0}</v></c>')
                elif isinstance(cell.value, (int, float)):
                    cell_xmls.append(f'<c r="{coord}"{s_attr}><v>{cell.value}</v></c>')
                else:
                    ss_idx = self._intern_string(str(cell.value))
                    cell_xmls.append(f'<c r="{coord}"{s_attr} t="s"><v>{ss_idx}</v></c>')
            row_xmls.append(f'<row r="{row_idx}"{ht_attr}>' + "".join(cell_xmls) + "</row>")
        parts.append("<sheetData>" + "".join(row_xmls) + "</sheetData>")

        # conditionalFormatting (ECMA-376 child #8 — after sheetData, before dataValidations)
        for cf in sheet.conditional_formats:
            parts.append(
                f'<conditionalFormatting sqref="{xml_attr(cf.sqref)}">'
                f'<cfRule type="cellIs" dxfId="{cf.dxf_id}" priority="1" operator="{xml_attr(cf.operator)}">'
                f"<formula>{xml_text(cf.formula)}</formula>"
                "</cfRule>"
                "</conditionalFormatting>"
            )

        # dataValidations (ECMA-376 child #9)
        if sheet.validations:
            dv_nodes: list[str] = []
            for dv in sheet.validations:
                attrs = [f'type="{xml_attr(dv.val_type)}"']
                if dv.operator:
                    attrs.append(f'operator="{xml_attr(dv.operator)}"')
                if dv.allow_blank:
                    attrs.append('allowBlank="1"')
                attrs.append('showErrorMessage="1"')
                attrs.append('errorStyle="stop"')
                attrs.append(f'errorTitle="{xml_attr(dv.error_title)}"')
                attrs.append(f'error="{xml_attr(dv.error_message)}"')
                attrs.append(f'sqref="{xml_attr(dv.sqref)}"')
                f2_xml = f"<formula2>{xml_text(dv.formula2)}</formula2>" if dv.formula2 is not None else ""
                dv_nodes.append(
                    f'<dataValidation {" ".join(attrs)}>'
                    f"<formula1>{xml_text(dv.formula1)}</formula1>{f2_xml}"
                    "</dataValidation>"
                )
            parts.append(f'<dataValidations count="{len(dv_nodes)}">' + "".join(dv_nodes) + "</dataValidations>")

        # pageMargins & pageSetup
        parts.append('<pageMargins left="0.5" right="0.5" top="0.7" bottom="0.7" header="0.3" footer="0.3"/>')

        # tableParts (ECMA-376 child #12) — Table owns its autoFilter; no worksheet autoFilter!
        if table_id is not None:
            parts.append('<tableParts count="1"><tablePart r:id="rId1"/></tableParts>')

        parts.append("</worksheet>")
        return "".join(parts)


# ---------------------------------------------------------------------------
# Pure-stdlib XLSX Reader
# ---------------------------------------------------------------------------

def _local_name(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _parse_number(raw: str) -> int | float:
    num = float(raw)
    if num.is_integer() and "." not in raw and "e" not in raw.lower():
        try:
            return int(raw)
        except ValueError:
            return int(num)
    if num.is_integer():
        return int(num)
    return num


def _extract_rich_text(element: ET.Element) -> str:
    chunks: list[str] = []
    for child in element.iter():
        if _local_name(child.tag) == "t" and child.text is not None:
            chunks.append(child.text)
    return "".join(chunks)


@dataclass
class XlsxReadSheet:
    title: str
    state: str
    cells: dict[tuple[int, int], Any]
    max_row: int
    max_col: int

    def cell_value(self, row: int, col: int) -> Any:
        return self.cells.get((row, col))

    def row_values(self, row: int, max_col: int | None = None) -> list[Any]:
        limit = self.max_col if max_col is None else max_col
        return [self.cells.get((row, col)) for col in range(1, limit + 1)]

    def iter_rows(self, min_row: int = 1, max_col: int | None = None):
        limit = self.max_col if max_col is None else max_col
        for row in range(min_row, self.max_row + 1):
            yield row, [self.cells.get((row, col)) for col in range(1, limit + 1)]


@dataclass
class XlsxReadBook:
    sheets: dict[str, XlsxReadSheet]
    sheetnames: list[str]

    def __contains__(self, name: str) -> bool:
        return name in self.sheets

    def __getitem__(self, name: str) -> XlsxReadSheet:
        return self.sheets[name]


def _normalize_zip_target(base_dir: str, target: str) -> str:
    target = target.replace("\\", "/")
    if target.startswith("/"):
        return target.lstrip("/")
    if target.startswith("xl/"):
        return target
    parts = [p for p in (base_dir + "/" + target).split("/") if p and p != "."]
    resolved: list[str] = []
    for part in parts:
        if part == "..":
            if resolved:
                resolved.pop()
        else:
            resolved.append(part)
    return "/".join(resolved)


def read_xlsx(source: Path) -> XlsxReadBook:
    """Read an .xlsx workbook purely using stdlib zipfile + ElementTree."""
    try:
        archive = ZipFile(source, "r")
    except (BadZipFile, OSError) as exc:
        raise XlsxError(f"Cannot open XLSX file '{source}': {exc}") from exc

    with archive:
        names = set(archive.namelist())
        if "xl/workbook.xml" not in names or "xl/_rels/workbook.xml.rels" not in names:
            raise XlsxError(f"'{source}' is not a valid XLSX workbook (missing workbook metadata).")

        # Shared strings
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            for child in ss_root:
                if _local_name(child.tag) == "si":
                    shared_strings.append(_extract_rich_text(child))

        # Workbook relationships
        rels_root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        rid_to_target: dict[str, str] = {}
        for rel in rels_root:
            if _local_name(rel.tag) == "Relationship":
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "")
                if rid and target:
                    rid_to_target[rid] = _normalize_zip_target("xl", target)

        # Workbook sheets
        wb_root = ET.fromstring(archive.read("xl/workbook.xml"))
        sheet_entries: list[tuple[str, str, str]] = []
        for elem in wb_root.iter():
            if _local_name(elem.tag) == "sheet":
                title = elem.attrib.get("name", "")
                state = elem.attrib.get("state", "visible")
                rid = (
                    elem.attrib.get(f"{{{REL_OFFICE_NS}}}id")
                    or elem.attrib.get(f"{{{STRICT_REL_OFFICE_NS}}}id")
                    or ""
                )
                target = rid_to_target.get(rid, "")
                if title and target:
                    sheet_entries.append((title, state, target))

        sheets: dict[str, XlsxReadSheet] = {}
        sheetnames: list[str] = []
        for title, state, target in sheet_entries:
            if target not in names:
                raise XlsxError(f"Worksheet '{title}' target '{target}' is missing in '{source}'.")
            ws_root = ET.fromstring(archive.read(target))
            cells: dict[tuple[int, int], Any] = {}
            max_row = 0
            max_col = 0
            sheet_data = None
            for child in ws_root:
                if _local_name(child.tag) == "sheetData":
                    sheet_data = child
                    break
            if sheet_data is not None:
                auto_row = 0
                for row_el in sheet_data:
                    if _local_name(row_el.tag) != "row":
                        continue
                    row_attr = row_el.attrib.get("r")
                    row_idx = int(row_attr) if row_attr and row_attr.isdigit() else auto_row + 1
                    auto_row = row_idx
                    auto_col = 0
                    for cell_el in row_el:
                        if _local_name(cell_el.tag) != "c":
                            continue
                        coord = cell_el.attrib.get("r")
                        if coord:
                            parsed_row, col_idx = parse_cell_ref(coord)
                            row_idx = parsed_row
                        else:
                            col_idx = auto_col + 1
                        auto_col = col_idx

                        cell_type = cell_el.attrib.get("t", "")
                        formula_el = None
                        value_el = None
                        inline_el = None
                        for sub in cell_el:
                            lname = _local_name(sub.tag)
                            if lname == "f":
                                formula_el = sub
                            elif lname == "v":
                                value_el = sub
                            elif lname == "is":
                                inline_el = sub

                        value: Any = None
                        if formula_el is not None:
                            expr = (formula_el.text or "").strip()
                            value = expr if expr.startswith("=") else f"={expr}"
                        elif cell_type == "s":
                            if value_el is not None and value_el.text is not None:
                                idx = int(value_el.text)
                                value = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                        elif cell_type == "inlineStr":
                            value = _extract_rich_text(inline_el) if inline_el is not None else ""
                        elif cell_type == "str":
                            value = value_el.text if (value_el is not None and value_el.text is not None) else ""
                        elif cell_type == "b":
                            if value_el is not None and value_el.text is not None:
                                value = value_el.text.strip() in ("1", "true", "TRUE")
                        elif cell_type == "e":
                            value = value_el.text if (value_el is not None and value_el.text is not None) else "#ERROR!"
                        else:
                            if value_el is not None and value_el.text is not None and value_el.text.strip() != "":
                                value = _parse_number(value_el.text.strip())

                        if value is not None:
                            cells[(row_idx, col_idx)] = value
                            if row_idx > max_row:
                                max_row = row_idx
                            if col_idx > max_col:
                                max_col = col_idx
            sheets[title] = XlsxReadSheet(title=title, state=state, cells=cells, max_row=max_row, max_col=max_col)
            sheetnames.append(title)

        return XlsxReadBook(sheets=sheets, sheetnames=sheetnames)


# ---------------------------------------------------------------------------
# Lightweight XLSX cell patcher (useful for CLI automation & tests without openpyxl)
# ---------------------------------------------------------------------------

def patch_xlsx_sheet(
    path: Path,
    sheet_name: str,
    *,
    updates: dict[str, Any] | None = None,
    append_rows: list[list[Any]] | None = None,
    delete_rows: set[int] | None = None,
) -> None:
    """Modify cells/rows of an existing worksheet while keeping baseline & other sheets intact."""
    updates = updates or {}
    append_rows = append_rows or []
    delete_rows = delete_rows or set()

    ET.register_namespace("", MAIN_NS)
    ET.register_namespace("r", REL_OFFICE_NS)

    with ZipFile(path, "r") as zin:
        items = {name: zin.read(name) for name in zin.namelist()}

    rels_root = ET.fromstring(items["xl/_rels/workbook.xml.rels"])
    rid_to_target: dict[str, str] = {}
    for rel in rels_root:
        if _local_name(rel.tag) == "Relationship":
            rid_to_target[rel.attrib["Id"]] = _normalize_zip_target("xl", rel.attrib["Target"])

    wb_root = ET.fromstring(items["xl/workbook.xml"])
    target_path = ""
    for elem in wb_root.iter():
        if _local_name(elem.tag) == "sheet" and elem.attrib.get("name") == sheet_name:
            rid = elem.attrib.get(f"{{{REL_OFFICE_NS}}}id") or elem.attrib.get(f"{{{STRICT_REL_OFFICE_NS}}}id") or ""
            target_path = rid_to_target.get(rid, "")
            break
    if not target_path or target_path not in items:
        raise XlsxError(f"Worksheet '{sheet_name}' not found in '{path}'.")

    ws_root = ET.fromstring(items[target_path])
    sheet_data = ws_root.find(f"{{{MAIN_NS}}}sheetData")
    if sheet_data is None:
        raise XlsxError(f"Worksheet '{sheet_name}' has no sheetData.")

    # Parse existing rows into a map
    row_elements: dict[int, ET.Element] = {}
    for row_el in list(sheet_data):
        if _local_name(row_el.tag) == "row":
            r_num = int(row_el.attrib["r"])
            if r_num in delete_rows:
                sheet_data.remove(row_el)
            else:
                row_elements[r_num] = row_el

    def _set_cell_element(row_el: ET.Element, row_idx: int, col_idx: int, value: Any) -> None:
        coord = cell_ref(row_idx, col_idx)
        existing = None
        for c in row_el:
            if _local_name(c.tag) == "c" and c.attrib.get("r") == coord:
                existing = c
                break
        if existing is None:
            existing = ET.Element(f"{{{MAIN_NS}}}c", {"r": coord})
            row_el.append(existing)
        # Clear previous children & type
        for child in list(existing):
            existing.remove(child)
        existing.attrib.pop("t", None)

        if value is None:
            return
        if isinstance(value, str) and value.startswith("="):
            f_el = ET.SubElement(existing, f"{{{MAIN_NS}}}f")
            f_el.text = value[1:]
        elif isinstance(value, bool):
            existing.attrib["t"] = "b"
            v_el = ET.SubElement(existing, f"{{{MAIN_NS}}}v")
            v_el.text = "1" if value else "0"
        elif isinstance(value, (int, float)):
            v_el = ET.SubElement(existing, f"{{{MAIN_NS}}}v")
            v_el.text = str(value)
        else:
            existing.attrib["t"] = "inlineStr"
            is_el = ET.SubElement(existing, f"{{{MAIN_NS}}}is")
            t_el = ET.SubElement(is_el, f"{{{MAIN_NS}}}t")
            t_el.text = str(value)

    for coord, value in updates.items():
        r_idx, c_idx = parse_cell_ref(coord)
        row_el = row_elements.get(r_idx)
        if row_el is None:
            row_el = ET.Element(f"{{{MAIN_NS}}}row", {"r": str(r_idx)})
            sheet_data.append(row_el)
            row_elements[r_idx] = row_el
        _set_cell_element(row_el, r_idx, c_idx, value)

    next_row = (max(row_elements) + 1) if row_elements else 1
    for values in append_rows:
        row_el = ET.Element(f"{{{MAIN_NS}}}row", {"r": str(next_row)})
        sheet_data.append(row_el)
        row_elements[next_row] = row_el
        for c_idx, val in enumerate(values, 1):
            _set_cell_element(row_el, next_row, c_idx, val)
        next_row += 1

    # Re-sort rows & cells by index so Excel stays valid.
    sorted_rows = sorted(row_elements.items(), key=lambda pair: pair[0])
    for child in list(sheet_data):
        sheet_data.remove(child)
    for _, r_el in sorted_rows:
        cells_sorted = sorted(
            [c for c in list(r_el) if _local_name(c.tag) == "c"],
            key=lambda c: parse_cell_ref(c.attrib["r"])[1],
        )
        for c in list(r_el):
            r_el.remove(c)
        for c in cells_sorted:
            r_el.append(c)
        sheet_data.append(r_el)

    items[target_path] = ET.tostring(ws_root, encoding="utf-8", xml_declaration=True)
    with ZipFile(path, "w", compression=ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)
