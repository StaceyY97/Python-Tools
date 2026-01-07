# Copilot / Agent Instructions for this repository

Short summary
- Single-file Tkinter GUI tool: `PlanB.py` (main class `VBAConverterApp`).
- Purpose: import, normalize and check Excel surveillance data and split results into township sheets.
- Core libraries: `pandas`, `openpyxl`, `tkinter` (builtin).

Big-picture architecture
- UI-driven, single-process desktop app (no server). The `main()` function creates `VBAConverterApp` and runs the Tk UI.
- Workflow is implemented as four sequenced steps mapped to methods: `run_A_DataImport`, `run_B_Coding`, `run_C_UpdateDatabasePerMiss`, `run_D_DoCheckAndDevide`. `run_all_steps()` orchestrates them with user confirmations.
- Data flow: two input Excel files are opened: the primary workbook (expects sheets `Source`, `Ledger`, `Database_Ledger`, `Database_Code`) and a second workbook whose first worksheet is referenced as `FA` containing the raw records. `load_workbook()` populates `self.sheet_objects` and `self.sheets_data`.
- Persistent mapping: `Database_Ledger` acts as a simple key→township memory store (openpyxl sheet). `Database_Code` supplies mapping of organization→code.

Important project-specific patterns and conventions
- Parameter-driven columns: many column names/indices are read from specific cells in `Source` (e.g. `B2/B3/B4` for disease types, `A7/A8/A9/A10` for column name lookups). Agents modifying logic should reference these exact cells.
- Hard-coded column mapping: `get_column_index()` maps letters R/J/O/U to numeric indices (18,10,15,21). When changing column logic, update this function and search for uses (e.g. `self.get_column_index('J')`).
- Color-based marks: `get_cell_color()` reads cell fill colors (openpyxl) and `check_same_date_marking` / `check_continuous_dates` set `PatternFill` start colors from `Source`-declared color values.
- Date parsing: `parse_date()` supports a few string formats (`%Y-%m-%d`, `%Y/%m/%d`, `%Y.%m.%d`) — extend here if input may use other formats.
- Data structures: follow these names when adding features — `parameters`, `code_dict`, `memory_dict`, `township_dict`, `dictionaries`, `sheet_devided` (used across steps).

Integration points & external expectations
- Input Excel sheets required: `Source`, `Ledger`, `Database_Code`, (optional) `Database_Ledger`. The FA file must have a header row and the fields referenced by the `Source` sheet.
- Output: saved Excel files with suffixes `_step1`, `_step2`, `_step3`, `_final` appended to the input filename; `save_results()` will add _1/_2 suffixes if filenames clash.
- Dependencies: add `pandas` and `openpyxl` to the environment. `tkinter` is required for the UI (usually included with Python on Windows).

Developer workflows / run & debug
- Run locally (Windows PowerShell):
  python PlanB.py
- Use an interactive debugger (e.g. VS Code) and set breakpoints inside `VBAConverterApp` methods. The app is UI-driven; to exercise logic without UI, import `PlanB` and call specific methods after initializing `VBAConverterApp` with a `tk.Tk()` root.
- Create a venv and install deps:
  python -m venv .venv
  .\.venv\Scripts\Activate.ps1
  pip install pandas openpyxl

Code change guidance for agents
- Preserve UI strings and method names: external users rely on button labels and the four-step flow. Rename only with strong justification.
- When modifying sheet access, prefer using explicit sheet name checks (e.g. `if 'Source' in wb.sheetnames`) — many branches log a warning and continue.
- Keep Excel I/O localized: use `load_workbook()`, `save_results()` and the `sheet_objects` mapping; avoid direct global workbook access elsewhere.
- Tests: no test harness exists; validate changes by running the UI and loading representative Excel files.

Examples of quick changes an agent might make
- To support an additional date format, extend `parse_date()` with the new `strftime` pattern.
- To add a new finding rule, add a new entry into `self.parameters['finding_types']` and call new checking functions from `check_dict()`.

Files to inspect for concrete examples
- `PlanB.py` — entire application logic and the source of truth for dataflow and UX.

If something's unclear
- Ask for a sample input Excel (sanitized) or a short description of how the `Source` sheet is filled in your current files — that lets the agent validate assumptions about column names and parameter cell locations.

End of instructions — please review and tell me which sections need more detail or examples.
