"""Automated tests for pure-stdlib XLSX I/O, schema-driven workbook validation,
Excel OOXML compatibility, and full Godot 4.7 + Python CLI round-trip.
"""
from __future__ import annotations

import copy
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile

PROJECT_ROOT = Path(__file__).resolve().parents[1]
PYTHON_DIR = PROJECT_ROOT / "addons" / "excel_balance" / "python"
if str(PYTHON_DIR) not in sys.path:
    sys.path.insert(0, str(PYTHON_DIR))

from workbook import WorkbookError, main as cli_main, read_workbook, write_workbook  # noqa: E402
from xlsx_io import MAIN_NS, patch_xlsx_sheet  # noqa: E402


def _sample_document() -> dict:
    schema = json.loads((PROJECT_ROOT / "balance_schema.json").read_text(encoding="utf-8"))
    return {
        "format": 1,
        "schema": schema,
        "data": {
            "items": {
                "iron_sword": {
                    "display_name": "Iron Sword",
                    "category": "weapon",
                    "rarity": "common",
                    "buy_price": 120,
                    "sell_price": 60,
                    "attack_bonus": 14,
                    "defense_bonus": 0,
                    "heal_amount": 0,
                    "weight": 3.2,
                    "stackable": False,
                    "max_stack": 1,
                    "tags": ["melee", "starter"],
                },
                "health_potion": {
                    "display_name": "Health Potion",
                    "category": "consumable",
                    "rarity": "common",
                    "buy_price": 40,
                    "sell_price": 18,
                    "attack_bonus": 0,
                    "defense_bonus": 0,
                    "heal_amount": 75,
                    "weight": 0.35,
                    "stackable": True,
                    "max_stack": 20,
                    "tags": ["healing", "alchemy"],
                },
            },
            "enemies": {
                "forest_slime": {
                    "display_name": "Forest Slime",
                    "archetype": "beast",
                    "level": 1,
                    "max_hp": 45,
                    "attack": 8,
                    "defense": 3,
                    "move_speed": 2.4,
                    "xp_reward": 15,
                    "gold_reward": 6,
                    "is_boss": False,
                    "drop_item_id": "health_potion",
                    "drop_chance": 0.2,
                },
            },
            "shops": {
                "village_general": {
                    "display_name": "Village General Store",
                    "restock_days": 2,
                    "buy_markup": 1.0,
                    "sell_markdown": 0.5,
                    "open_at_start": True,
                    "featured_item_id": "health_potion",
                    "item_prices": {"health_potion": 40, "iron_sword": 125},
                },
                "ironforge_smithy": {
                    "display_name": "Ironforge Smithy",
                    "restock_days": 4,
                    "buy_markup": 1.1,
                    "sell_markdown": 0.55,
                    "open_at_start": True,
                    "featured_item_id": "iron_sword",
                    "item_prices": {"iron_sword": 115},
                },
            },
        },
    }


class XlsxWorkbookTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.xlsx_path = Path(self.temp.name) / "balance.xlsx"
        self.doc = _sample_document()
        write_workbook(self.doc, self.xlsx_path)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def test_lossless_round_trip_and_baseline_preservation(self) -> None:
        payload = read_workbook(self.xlsx_path)
        self.assertEqual(payload["baseline"], self.doc["data"])
        self.assertEqual(payload["data"], self.doc["data"])

        # Edit iron_sword (sorted row 3 after health_potion row 2) buy_price col E -> 150
        patch_xlsx_sheet(self.xlsx_path, "Items", updates={"E3": 150, "M3": "melee, upgraded"})
        edited = read_workbook(self.xlsx_path)
        self.assertEqual(edited["data"]["items"]["iron_sword"]["buy_price"], 150)
        self.assertEqual(edited["data"]["items"]["iron_sword"]["tags"], ["melee", "upgraded"])
        self.assertEqual(edited["baseline"], self.doc["data"])

    def test_overwrite_protection_by_default(self) -> None:
        with self.assertRaisesRegex(WorkbookError, "already exists"):
            write_workbook(self.doc, self.xlsx_path, overwrite=False)
        write_workbook(self.doc, self.xlsx_path, overwrite=True)

    def test_matrix_toggle_and_axis_reordering(self) -> None:
        # Sorted shops: row 3 = ironforge_smithy, row 4 = village_general
        # Sorted items: col C = health_potion, col D = iron_sword
        patch_xlsx_sheet(self.xlsx_path, "Shop Prices", updates={"C3": 42, "D3": 0})
        data = read_workbook(self.xlsx_path)["data"]
        self.assertEqual(data["shops"]["ironforge_smithy"]["item_prices"], {"health_potion": 42})

        # Negative values also disable stock
        patch_xlsx_sheet(self.xlsx_path, "Shop Prices", updates={"C3": -5})
        data = read_workbook(self.xlsx_path)["data"]
        self.assertEqual(data["shops"]["ironforge_smithy"]["item_prices"], {})

        # Editing reference display names does not affect imported IDs or prices
        patch_xlsx_sheet(self.xlsx_path, "Shop Prices", updates={"B3": "Ignored Name", "C2": "Ignored Item"})
        self.assertEqual(read_workbook(self.xlsx_path)["data"]["shops"]["ironforge_smithy"]["item_prices"], {})

    def test_validation_rejects_formulas_bad_types_and_missing_rows(self) -> None:
        for bad_val in ("=1+2", "oops", 12.5, -1, True):
            with self.subTest(bad_val=bad_val):
                write_workbook(self.doc, self.xlsx_path, overwrite=True)
                patch_xlsx_sheet(self.xlsx_path, "Items", updates={"E2": bad_val})
                with self.assertRaisesRegex(WorkbookError, "Items row 2"):
                    read_workbook(self.xlsx_path)

        # Decimal precision overflow (> 2 decimals on weight col J)
        write_workbook(self.doc, self.xlsx_path, overwrite=True)
        patch_xlsx_sheet(self.xlsx_path, "Items", updates={"J2": 1.234})
        with self.assertRaisesRegex(WorkbookError, "decimal place"):
            read_workbook(self.xlsx_path)

        # Invalid foreign-key reference on Enemies drop_item_id col L
        write_workbook(self.doc, self.xlsx_path, overwrite=True)
        patch_xlsx_sheet(self.xlsx_path, "Enemies", updates={"L2": "unknown_item"})
        with self.assertRaisesRegex(WorkbookError, "unknown reference ID"):
            read_workbook(self.xlsx_path)

        # Deleted master row
        write_workbook(self.doc, self.xlsx_path, overwrite=True)
        patch_xlsx_sheet(self.xlsx_path, "Items", delete_rows={3})
        with self.assertRaisesRegex(WorkbookError, "rows cannot be deleted"):
            read_workbook(self.xlsx_path)

        # Renamed column header
        write_workbook(self.doc, self.xlsx_path, overwrite=True)
        patch_xlsx_sheet(self.xlsx_path, "Items", updates={"A1": "Renamed Header"})
        with self.assertRaisesRegex(WorkbookError, "column headers"):
            read_workbook(self.xlsx_path)

    def test_ooxml_tables_never_overlap_worksheet_autofilters(self) -> None:
        ns = {"s": MAIN_NS}
        with ZipFile(self.xlsx_path, "r") as archive:
            table_sheets = 0
            for name in archive.namelist():
                if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                    root = ET.fromstring(archive.read(name))
                    if root.find("s:tableParts", ns) is not None:
                        table_sheets += 1
                        self.assertIsNone(root.find("s:autoFilter", ns), f"Duplicate autoFilter in {name}")
                elif name.startswith("xl/tables/table") and name.endswith(".xml"):
                    root = ET.fromstring(archive.read(name))
                    af = root.find("s:autoFilter", ns)
                    self.assertIsNotNone(af, f"Missing table autoFilter in {name}")
                    self.assertEqual(af.attrib.get("ref"), root.attrib.get("ref"))
            self.assertGreaterEqual(table_sheets, 4)

    def test_ooxml_conditional_fill_has_both_fg_and_bg_color(self) -> None:
        ns = {"s": MAIN_NS}
        with ZipFile(self.xlsx_path, "r") as archive:
            root = ET.fromstring(archive.read("xl/styles.xml"))
            fills = root.findall("s:dxfs/s:dxf/s:fill/s:patternFill", ns)
            self.assertTrue(fills)
            for fill in fills:
                fg = fill.find("s:fgColor", ns)
                bg = fill.find("s:bgColor", ns)
                self.assertIsNotNone(fg)
                self.assertIsNotNone(bg)
                self.assertEqual(fg.attrib, bg.attrib)

    def test_ooxml_metadata_sheets_are_very_hidden(self) -> None:
        ns = {"s": MAIN_NS}
        with ZipFile(self.xlsx_path, "r") as archive:
            wb = ET.fromstring(archive.read("xl/workbook.xml"))
            states = {s.attrib["name"]: s.attrib.get("state", "visible") for s in wb.findall("s:sheets/s:sheet", ns)}
            self.assertEqual(states.get("_baseline"), "veryHidden")
            self.assertEqual(states.get("_choices"), "veryHidden")
            defined = {d.attrib["name"] for d in wb.findall("s:definedNames/s:definedName", ns)}
            self.assertIn("choice_items", defined)
            self.assertIn("choice_enemies", defined)
            self.assertIn("choice_shops", defined)


class EndToEndGodotCliTests(unittest.TestCase):
    """Full export -> edit -> check -> apply -> conflict round-trip in an isolated project copy."""

    @staticmethod
    def _find_godot() -> str | None:
        env_bin = os.getenv("GODOT_BIN")
        if env_bin and Path(env_bin).is_file():
            return env_bin
        for candidate in ("godot", "godot4"):
            found = shutil.which(candidate)
            if found:
                return found
        return None

    def test_full_cli_round_trip_with_godot(self) -> None:
        godot = self._find_godot()
        if not godot:
            self.skipTest("Set GODOT_BIN (or add godot to PATH) to run end-to-end Godot CLI tests.")

        with tempfile.TemporaryDirectory(prefix="excel_balance_e2e_") as tmp:
            tmp_project = Path(tmp) / "project"
            tmp_project.mkdir(parents=True, exist_ok=True)
            # Copy minimal project files so real demo .tres resources are never touched.
            for rel in ("project.godot", "balance_schema.json", "icon.svg", "addons", "demo"):
                src = PROJECT_ROOT / rel
                dst = tmp_project / rel
                if src.is_dir():
                    shutil.copytree(src, dst, ignore=shutil.ignore_patterns("__pycache__", "*.xlsx"))
                elif src.exists():
                    shutil.copy2(src, dst)

            wb_path = tmp_project / "demo" / "e2e_balance.xlsx"

            # 1. Export
            rc = cli_main([
                "export",
                "--project", str(tmp_project),
                "--workbook", str(wb_path),
                "--godot", godot,
            ])
            self.assertEqual(rc, 0)
            self.assertTrue(wb_path.is_file())

            # Locate iron_sword row in Items sheet
            initial = read_workbook(wb_path)
            self.assertEqual(initial["data"]["items"]["iron_sword"]["buy_price"], 120)
            sorted_item_ids = sorted(initial["data"]["items"].keys())
            iron_row = sorted_item_ids.index("iron_sword") + 2  # row 1 is header

            # 2. Modify XLSX (iron_sword buy_price 120 -> 145)
            patch_xlsx_sheet(wb_path, "Items", updates={f"E{iron_row}": 145})

            # 3. Check (dry run must not modify .tres)
            sword_tres = tmp_project / "demo" / "data" / "items" / "iron_sword.tres"
            before_text = sword_tres.read_text(encoding="utf-8")
            rc_check = cli_main([
                "check",
                "--project", str(tmp_project),
                "--workbook", str(wb_path),
                "--godot", godot,
            ])
            self.assertEqual(rc_check, 0)
            self.assertEqual(sword_tres.read_text(encoding="utf-8"), before_text)

            # 4. Apply (writes .tres cleanly)
            rc_apply = cli_main([
                "apply",
                "--project", str(tmp_project),
                "--workbook", str(wb_path),
                "--godot", godot,
            ])
            self.assertEqual(rc_apply, 0)
            after_text = sword_tres.read_text(encoding="utf-8")
            self.assertIn("buy_price = 145", after_text)

            # 5. Simulate 3-way conflict: change .tres directly AND change workbook to a different value
            sword_tres.write_text(after_text.replace("buy_price = 145", "buy_price = 199"), encoding="utf-8")
            patch_xlsx_sheet(wb_path, "Items", updates={f"E{iron_row}": 165})
            rc_conflict = cli_main([
                "apply",
                "--project", str(tmp_project),
                "--workbook", str(wb_path),
                "--godot", godot,
            ])
            self.assertEqual(rc_conflict, 1)
            self.assertIn("buy_price = 199", sword_tres.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
