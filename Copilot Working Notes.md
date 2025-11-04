# Copilot Working Notes

## Big Picture
- Single Streamlit app (`configure_Excel.py`) that loads Excel/CSV inputs, interprets a spreadsheet-based configuration, and emits processed Excel downloads.
- Two execution modes share the same utility functions: **Merge & Filter Multiple Files** (parallel per-sheet runs) and **Process Single File** (concat all sources first).
- Pipeline always follows `column selection → optional joins → optional filters → export`, with Streamlit session state caching intermediate data.

## Key Files & Structures
- `configure_Excel.py`: contains the entire app, including helpers `load_excel_file`, `parse_config`, `select_columns_from_sheet`, `execute_joins`, `apply_row_filters`.
- Configuration contract:
  - `columns_to_select`: wide (`sheet1`, `sheet2`, `default_value`) or long form (`sheet_name`, `column_name`).
  - `join_conditions`: requires `left_on`, `right_on`; optional `select_columns_from_right` (comma/semicolon delimited); defaults to `how="left"`.
  - `row_filters`: `filter_id/id`, `expression`, `apply_by_default`, optional `output_sheet_name`.
- Session keys: `final_results`, `all_filter_info`, `single_file_results`, `single_file_filter_info`.

## Workflow Essentials
- Run locally with `streamlit run configure_Excel.py`; no additional services.
- Dependencies: `streamlit`, `pandas`, `openpyxl`, standard lib (`io`, `json`, `base64`, `re`).
- CSV uploads are treated as single-sheet workbooks named after the file; Excel uploads leverage `read_excel(sheet_name=None)`.

## Implementation Patterns
- Column selection returns ordered DataFrame, inserting `pd.NA` or configured defaults while warning for missing columns.
- Joins clone Sheet2 per run, enforce suffix `_j{i}` to avoid collisions, and skip joins with missing keys while warning.
- Filters first attempt `DataFrame.query`, fall back to `eval`, and coerce numeric columns when type errors surface. Filter telemetry recorded as `[{"id","expression","before","after","status"}]`.
- Sheet names in downloads sanitized via `re.sub(r'[\\/*?:\[\]]','_')[:31]`.
- Manual config augmentation handled via Streamlit forms, mutating in-memory `cfg` only for current session.

## Conventions & Gotchas
- All uploaded Sheet1 tabs receive a `date` column set to `pd.to_datetime('today').date()`.
- Absent configuration triggers warnings and defaults to “use all columns/no joins/no filters”.
- Filters marked `apply_by_default=False` are ignored unless surfaced in custom UI; replicate logic when adding new trigger points.
- Streamlit reruns on widget change; protect expensive operations with button-guarded blocks (see `Generate Final Report`, `Process File`).

## Extending / Debugging Tips
- When introducing new config sheets, extend `parse_config` with backward-compatible parsing—avoid breaking existing formats.
- For reproducible debugging, print or `st.json` the parsed config structure before pipeline execution.
- Use `st.session_state` for sharing data across reruns; clear entries when switching modes to avoid stale previews.