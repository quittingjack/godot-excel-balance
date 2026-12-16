# Godot Excel Balance

**Edit dozens (or hundreds) of Godot `.tres` balance Resources comfortably in Microsoft Excel or LibreOffice Calc — with strict validation, 3-way conflict safety, native Editor Undo/Redo, optional save watching, and zero Python pip dependencies.**

> **Source of truth:** Your `.tres` Resources stay the single source of truth for Godot at runtime. Excel (`.xlsx`) is a batch editing and review interface — this plugin never reads `.xlsx` files at game runtime.

![RPG Demo Resource Viewer](docs/demo_viewer.png)

---

## Why This Tool Exists

Tuning game balance in the Godot Inspector is tedious when you want to compare 50 items, 30 enemies, and a 2D shop price matrix side-by-side. Exporting plain CSVs loses dropdowns, number bounds, formulas, and overwrites edits made by teammates or AI agents inside Godot.

**Godot Excel Balance** solves this with a schema-driven bridge:

```text
  Godot .tres Resources (source of truth)
          ▲                     │
          │ apply / undo        │ export (via Godot Resource API)
          │                     ▼
  balance_schema.json ──► .xlsx Workbook (styled yellow editable cells,
                           dropdowns, formulas, 2D matrices, hidden _baseline)
                                │
                  Edit in Excel / LibreOffice / AI Agent
                                │
                                ▼
                   Validate & 3-Way Diff (check / apply)
```

### Key Features

- **Zero external Python dependencies** — uses a bundled pure-stdlib OOXML reader/writer (`addons/excel_balance/python/xlsx_io.py`, Python 3.10+ only, no `pip install` needed).
- **100% schema-driven** — register any Godot `Resource` folders, classes, columns, foreign-key dropdowns, 2D `Dictionary` matrices, and custom cross-field validation hooks via `balance_schema.json`.
- **3-way conflict detection** — embeds a `veryHidden` `_baseline` sheet in every exported workbook and tracks applied history in `.godot/excel_balance/history/`. Untouched cells never overwrite newer edits made inside Godot; editing the same field to different values in both places cleanly blocks the entire batch.
- **Atomic saves & dirty-Inspector protection** — rejects writes if another Godot tab has unsaved edits to an affected `.tres`, rolls back all files if a save fails mid-batch, and synchronizes Godot's in-memory `ResourceLoader` cache.
- **Native Godot Editor Undo/Redo** — every `Apply Workbook` action from the dock can be undone/redone with `Ctrl+Z` / `Ctrl+Y`.
- **Debounced Save Watcher** — optional `Auto-apply on save` toggle syncs `.tres` files automatically 1 second after you press `Ctrl+S` in Excel or LibreOffice.
- **Headless CLI for CI & AI Agents** — run `export`, `check`, and `apply` non-interactively from PowerShell or Python.

---

## 60-Second Quick Start

### Option A — Try the Godot Editor Dock (Human Workflow)

1. Open `project.godot` in **Godot 4.7+** (the **Excel Balance** plugin is pre-enabled).
2. Open the dock via **`Project → Tools → Excel Balance`** (or click the **Excel Balance** tab in the bottom panel).
3. Click **`Open Workbook`** to open the pre-generated `demo/balance_workbook.xlsx` in Excel or LibreOffice Calc.
4. Change a yellow cell — for example, on the **Items** sheet, change `Iron Sword` **Buy Price** from `120` to `150` — and save the workbook (`Ctrl+S`).
5. Back in Godot:
   - Click **`Validate Only`** to preview the exact diff without touching any `.tres` files.
   - Click **`Apply Workbook`** to write the change into `demo/data/items/iron_sword.tres` (press `Ctrl+Z` anytime to undo!).
6. Press **`F5`** (or run `res://demo/demo_scene.tscn`) to see all `.tres` items, enemies, shops, and the 2D shop price matrix loaded live in-game. Click **`Reload .tres from Disk`** after applying more edits!

### Option B — Try the CLI (Terminal / AI-Agent Workflow)

Make sure `python` (3.10+) is installed and pass your Godot 4.7 binary via `-Godot` (or set `$env:GODOT_BIN`):

```powershell
# Point to your Godot 4.7+ executable once (or pass -Godot <path> to each command)
$env:GODOT_BIN = "C:\path\to\Godot_v4.7.2-stable_win64.exe"

# 1. Dry-run validation of the pre-generated workbook (writes nothing)
.\excel_balance.ps1 -Action check

# 2. Export a brand-new workbook from current .tres resources
.\excel_balance.ps1 -Action export -Workbook ".\demo\balance_fresh.xlsx"

# 3. Apply validated edits from Excel back into .tres resources
.\excel_balance.ps1 -Action apply
```

---

## Editor Dock Walkthrough

Open via **`Project → Tools → Excel Balance`** or the bottom **Excel Balance** panel.

![Excel Balance Editor Dock](docs/editor_dock.png)

| Control | What It Does |
| --- | --- |
| **Workbook (.xlsx)** | Path to the `.xlsx` file you are editing (`res://` or absolute path). Saved per-project in Editor metadata. |
| **Browse…** *(next to Workbook)* | Opens a file picker to select an existing `.xlsx` workbook. |
| **Schema (.json)** | Path to `balance_schema.json`. Leave blank to use Project Setting `excel_balance/schema_path` (`res://balance_schema.json`). |
| **Browse…** *(next to Schema)* | Opens a file picker to select a custom `.json` schema file. |
| **Python 3.10+** | Optional explicit Python executable path. Leave blank to auto-detect `EXCEL_BALANCE_PYTHON` or `python`/`python3` from `PATH`. Zero pip packages needed. |
| **Open Workbook** | Opens the selected `.xlsx` file in your OS default spreadsheet app (Excel / LibreOffice Calc). |
| **Apply Workbook** | Reads the workbook on a background thread, validates all rules + 3-way conflicts, writes changed `.tres` files atomically, refreshes FileSystem, and pushes an Editor Undo/Redo entry. |
| **Validate Only** | Dry-run: performs full XLSX parsing, schema validation, custom validator checks, and 3-way diff preview **without** writing any `.tres` files. |
| **Export Fresh Workbook...** | Scans all `.tres` Resources listed in the schema and saves a brand-new `.xlsx` workbook with fresh styling, dropdowns, formulas, and a new `_baseline` UUID. Never silently overwrites without confirmation. |
| **Auto-apply on save** | Enables the Editor Save Watcher (see below). |
| **Output Log (bottom text box)** | Displays either the exact list of changed fields (`sheet/id.field: before -> after`) or actionable errors with exact sheet name, row number, and column label. |

---

## Save Watcher Guide (`Auto-apply on save`)

When you check **`Auto-apply on save`**:

1. **Runs only inside the Godot Editor** (automatically disabled in headless runs and never bundled at runtime).
2. **Remembers the current file hash immediately** — toggling it ON will **not** unexpectedly apply edits that were already saved earlier. If you already saved edits before enabling watch, click **`Apply Workbook`** once first.
3. **1-second stability debounce** — polls the workbook's SHA-256 every `0.5s` and waits until the hash stays unchanged for `1.0s` before starting the background Python read. This prevents reading partial files while Excel is still writing.
4. **Mid-read safety check** — if you hit `Ctrl+S` again while a read is in progress, the stale job is safely discarded and the next stable save will apply cleanly.
5. **Settings persistence** — workbook path, schema path, Python path, and watcher toggle are stored in local Godot Editor project metadata (not committed to git and never written into game saves).

---

## CLI & AI-Agent Commands

Everything the Editor dock can do is also available headlessly for CI pipelines and AI agents.

### Cross-Platform Python CLI (`addons/excel_balance/python/workbook.py`)

```powershell
# Export .tres -> .xlsx (fails if file already exists unless --overwrite is passed)
python addons/excel_balance/python/workbook.py export --workbook demo/balance_workbook.xlsx --overwrite

# Dry-run validate .xlsx against current .tres resources
python addons/excel_balance/python/workbook.py check --workbook demo/balance_workbook.xlsx

# Validate and apply changes into .tres resources
python addons/excel_balance/python/workbook.py apply --workbook demo/balance_workbook.xlsx
```

Optional flags:
- `--schema <path>` — override `balance_schema.json` (accepts `res://...` or filesystem path)
- `--project <dir>` — path to Godot project root (defaults to repository root)
- `--godot <exe>` — explicit Godot binary (or set the `GODOT_BIN` environment variable)
- `--overwrite` — allow replacing an existing `.xlsx` file during `export`

### PowerShell Wrapper (`excel_balance.ps1`)

Works on both **Windows PowerShell 5.1** and **PowerShell 7+**:

```powershell
.\excel_balance.ps1 -Action export -Overwrite
.\excel_balance.ps1 -Action check
.\excel_balance.ps1 -Action apply
# Or pass an explicit Godot binary:
.\excel_balance.ps1 -Action check -Godot "C:\path\to\Godot_v4.7.2-stable_win64.exe"
```

### Recommended Workflow for AI Agents

When asking an AI coding agent to adjust game balance:
1. Have the agent edit `.tres` Resources directly **or** edit the `.xlsx` workbook via `xlsx_io.patch_xlsx_sheet()`.
2. Run `check` first to verify zero validation errors and inspect the exact diff.
3. Run `apply` to write `.tres` files through Godot's real `ResourceSaver` API (preserving `.tres` formatting, typed arrays, and `StringName` properties).
4. If `.tres` files were added, removed, or edited directly in Godot, run `export --overwrite` to refresh `demo/balance_workbook.xlsx` with a clean baseline.

---

## Adapting `balance_schema.json` for Your Own Project

`balance_schema.json` declares which `.tres` folders and properties map to Excel sheets. Zero GDScript changes inside `addons/excel_balance/` are needed!

### Minimal Schema Example

```json
{
  "schema_version": 1,
  "title": "My Game Balance",
  "validator_script": "res://scripts/my_balance_validator.gd",
  "sheets": [
    {
      "id": "weapons",
      "title": "Weapons",
      "folder": "res://data/weapons",
      "resource_class": "WeaponData",
      "id_field": "id",
      "description": "All player weapons.",
      "columns": [
        { "field": "id", "label": "Weapon ID", "type": "id" },
        { "field": "display_name", "label": "Name", "type": "string", "required": true },
        { "field": "damage", "label": "Damage", "type": "int", "min": 1, "max": 9999 },
        { "field": "crit_chance", "label": "Crit Chance", "type": "float", "min": 0.0, "max": 1.0, "decimals": 2 },
        { "field": "element", "label": "Element", "type": "enum", "values": ["physical", "fire", "ice"] },
        { "field": "two_handed", "label": "Two-Handed", "type": "bool" },
        { "field": "ammo_item_id", "label": "Ammo ID", "type": "ref", "ref_sheet": "items", "allow_empty": true },
        { "field": "tags", "label": "Tags", "type": "string_list" },
        { "field": "dps_preview", "label": "Est. Crit Avg (Calc)", "type": "formula", "formula": "=ROUND(C{row}*(1+D{row}),1)", "number_format": "0.0" }
      ]
    }
  ],
  "matrices": [
    {
      "id": "shop_prices",
      "title": "Shop Prices",
      "row_sheet": "shops",
      "row_label_field": "display_name",
      "col_sheet": "weapons",
      "col_label_field": "display_name",
      "dict_field": "item_prices",
      "min": -1000000,
      "max": 1000000,
      "disabled_label": "Not Sold"
    }
  ]
}
```

### Supported Column Types

| `type` | Excel Representation | Validation & Options |
| --- | --- | --- |
| `id` | Gray read-only identifier | Must exist once per sheet; matches `id_field` on each `.tres` Resource (`String` or `StringName`). |
| `string` | Yellow editable text (or gray if `"read_only": true`) | `"required": true` blocks blank values; `"read_only": true` blocks Excel edits (great when localization lives in a separate text table). |
| `int` | Yellow integer (`#,##0`) | `"min"` and `"max"` bounds enforced in both Excel dropdown/validation and Python/Godot. Rejects decimals & formulas. |
| `float` | Yellow decimal (`0.##`) | `"min"`, `"max"`, and optional `"decimals"` (e.g. `2` rejects `1.234`). |
| `bool` | Yellow `Yes` / `No` dropdown | Converts cleanly to GDScript `bool`. |
| `enum` | Yellow dropdown | Use `"values": ["a", "b"]` for string properties, OR `"enum_map": {"One-Time": 0, "Daily": 1}` for GDScript integer `enum` properties. |
| `ref` | Yellow foreign-key dropdown | `"ref_sheet": "<sheet_id>"` populates Excel dropdown from hidden `_choices` and checks ID existence. Set `"allow_empty": true` if optional. |
| `string_list` | Yellow comma-separated text | Converts automatically to `Array[String]`, `Array[StringName]`, or `PackedStringArray`. Rejects duplicates; optional `"ref_sheet"` validates each entry. |
| `formula` | Gray read-only calculated cell | `"formula": "=E{row}*F{row}"` (`{row}` expands to row number). Never imported back to `.tres`. |

### Optional 2D Matrices (`matrices`)

Maps a `Dictionary` property (`dict_field`, e.g. `ShopData.item_prices`) across every `(row_sheet, col_sheet)` pair:
- Positive integers (`> 0`) are stored in the `Dictionary` as `{ col_id: price }`.
- `0` or negative integers remove the key and automatically gray out in Excel displaying `disabled_label` (e.g. `"Not Sold"`).
- Rows and columns are mapped strictly by their ID headers, never by display names.

### Optional Custom Validator Hook (`validator_script`)

Point `"validator_script"` to any GDScript file defining:

```gdscript
@tool
extends RefCounted

static func validate_catalog(records: Dictionary, resources: Dictionary) -> Array[String]:
	var errors: Array[String] = []
	# Inspect any cross-field or cross-sheet invariants and append error strings.
	return errors
```

See [demo/scripts/demo_balance_validator.gd](demo/scripts/demo_balance_validator.gd) for a working example enforcing `sell_price <= buy_price` and `max_stack == 1` on non-stackable items.

---

## Installing Into Another Godot 4 Project

1. Copy the entire `addons/excel_balance/` folder into your project's `addons/excel_balance/`.
2. *(Optional)* Copy `excel_balance.ps1` to your project root if you want the PowerShell CLI shortcut.
3. In Godot: **`Project → Project Settings → Plugins`** → enable **Excel Balance**.
4. Create a `balance_schema.json` at your project root (or configure **`Project Settings → Excel Balance → Schema Path`** and **`Default Workbook`**).
5. Open **`Project → Tools → Excel Balance`** and click **`Export Fresh Workbook...`**!
6. **Export exclusion tip:** When exporting your finished game, add `addons/excel_balance/*` to your export preset's exclude filter — it is an editor/dev tool and is never needed in shipped builds.

---

## Running Automated Tests

Run the full verification suite (Python XLSX/OOXML tests + End-to-End Godot CLI round-trip + Godot headless `BalanceModel` unit tests + EditorPlugin load check + Demo scene boot check):

```powershell
.\tests\run_all_tests.ps1 -Godot "C:\path\to\Godot_v4.7.2-stable_win64.exe"
```

Or run individual suites:

```powershell
# Python unit + OOXML compliance + E2E Godot CLI round-trip tests
$env:GODOT_BIN = "C:\path\to\Godot_v4.7.2-stable_win64.exe"
python -m unittest discover -s tests -p "test_*.py" -v

# Godot headless BalanceModel tests (schema, 3-way conflicts, dirty guard, atomic rollback)
& $env:GODOT_BIN --headless --path . --quit-after 1200 res://tests/balance_model_test.tscn
```

---

## Project Layout

```text
godot-excel-balance/
├── addons/excel_balance/
│   ├── plugin.cfg                  # Godot 4 Asset-Library plugin manifest
│   ├── plugin.gd                   # Registers bottom dock, Tools menu & ProjectSettings
│   ├── panel.tscn / panel.gd       # Editor dock UI, background Thread & Save Watcher
│   ├── balance_schema.gd           # Schema loader & validator
│   ├── balance_model.gd            # Resource scanner, 3-way merge, atomic save/rollback
│   ├── balance_io.gd               # Shared JSON & per-workbook history I/O
│   ├── cli/
│   │   ├── excel_balance_cli.tscn  # Headless CLI bridge scene
│   │   └── excel_balance_cli.gd
│   └── python/
│       ├── xlsx_io.py              # Zero-dependency pure-stdlib OOXML reader/writer
│       ├── workbook.py             # Schema-driven workbook builder, validator & CLI
│       └── .gdignore               # Keeps Python files out of Godot's resource scanner
├── balance_schema.json             # Demo schema (Items, Enemies, Shops + Shop Prices matrix)
├── excel_balance.ps1               # PowerShell 5.1 / 7+ CLI wrapper
├── demo/
│   ├── balance_workbook.xlsx       # Pre-generated sample workbook ready to open
│   ├── demo_scene.tscn / .gd       # Live RPG Resource viewer dashboard
│   ├── scripts/                    # ItemData, EnemyData, ShopData, DemoBalanceValidator
│   └── data/                       # Sample .tres Resources (items, enemies, shops)
├── tests/
│   ├── balance_model_test.tscn/.gd # Godot headless unit tests
│   ├── test_xlsx_and_workbook.py   # Python XLSX, OOXML & E2E CLI round-trip tests
│   └── run_all_tests.ps1           # One-command full test runner
├── docs/                           # Screenshots used in this README
├── project.godot                   # Out-of-the-box runnable Godot 4.7 project
├── icon.svg
└── LICENSE                         # MIT
```

---

## Troubleshooting FAQ

**Q: "Conflict on `items/iron_sword/buy_price`: both Godot and Excel modified this field."**
> Both the `.tres` file and the spreadsheet changed that exact field to different values since the last export/apply. Click **`Export Fresh Workbook...`** to create a fresh workbook from current `.tres` values and re-apply your intended change. (Untouched spreadsheet cells never trigger conflicts.)

**Q: "'res://demo/data/items/iron_sword.tres' has unsaved edits in the Godot Inspector/Editor."**
> You have unsaved changes open in the Inspector for one of the affected Resources. Save in Godot (`Ctrl+S`) first, then click **`Apply Workbook`** again.

**Q: "Master sheet rows cannot be added, removed, or renamed in Excel."**
> Creating or deleting `.tres` Resources is done inside Godot so UIDs, sub-resources, and script types stay clean. After adding or deleting `.tres` files in Godot, click **`Export Fresh Workbook...`** to update the spreadsheet.

**Q: "Editable cells must contain literal values, not formulas."**
> Yellow cells must hold plain numbers or text — never Excel formulas like `=E2*0.5`. If you want calculated helper previews, define a `"type": "formula"` column in `balance_schema.json` (rendered in gray and skipped on import).

**Q: "Python exited with code 9009 / Python not found."**
> Ensure Python 3.10+ is installed and on `PATH`, or paste the full path to `python.exe` into the **Python 3.10+** field in the dock (or set the `EXCEL_BALANCE_PYTHON` environment variable). No third-party packages (`openpyxl`, etc.) are required.

**Q: "Godot executable not found" when using the CLI.**
> Pass `--godot <path>` (or `-Godot <path>` in PowerShell), or set the `GODOT_BIN` environment variable to your Godot 4 executable.

**Q: I cleared `.godot/` or switched git branches/worktrees — what should I do?**
> Per-workbook applied history lives in `.godot/excel_balance/history/`. After deleting `.godot/` or switching checkouts, export a fresh workbook with **`Export Fresh Workbook...`** before continuing edits so the baseline matches your current branch.

---

## License

MIT License — see [LICENSE](LICENSE).
