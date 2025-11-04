# Detailed Specification

## Product Scope
The application delivers a configuration-driven spreadsheet processing pipeline. Business analysts modify an Excel-based configuration to select columns, join lookup tables, and apply row-level filters without editing Python code. The Streamlit UI hosts the entire workflow for both multi-sheet merge scenarios and single consolidated file processing.

## Functional Requirements

### Input Acquisition
- **Multiple-file mode** collects:
  - Sheet 1 workbook containing one or more tabs representing base datasets.
  - Sheet 2 workbook serving as a lookup reference.
  - Configuration workbook defining column selections, joins, and filters.
- **Single-file mode** accepts one or more data files plus a configuration workbook.
- CSV uploads are normalized into single-sheet dictionaries keyed by filename.
- Empty or invalid uploads trigger Streamlit error messages and return empty dictionaries to prevent crashes.

### Configuration Parsing
- `parse_config` consumes the configuration workbook and returns a normalized dictionary:
  - `columns_to_select["sheet1"]` and `.["sheet2"]` list dictionaries with `{"name", "default_value?"}` entries. Supports legacy two-column (sheet1/sheet2) worksheets and long-form `sheet_name/column_name`.
  - `join_conditions` list dictionaries requiring `left_on`, `right_on`. Optional properties: `left_sheet`, `right_sheet`, `how`, `select_columns_from_right`. Missing keys or columns trigger warnings and skip the join.
  - `row_filters` list dictionaries containing `id`, `expression`, `apply_by_default`, and optional `output_sheet_name`.
- Absent configuration sheets yield empty lists. No config file results in default pass-through behavior with warnings.

### Column Selection
- `select_columns_from_sheet` enforces configuration order, copies available columns, and injects placeholders for missing ones:
  - When `default_value` is specified, fills with the provided constant; otherwise populates with `pd.NA`.
  - Emits a warning listing missing columns to prompt configuration or data fixes.

### Join Execution
- `execute_joins` consumes the selected Sheet 1 DataFrame and the chosen Sheet 2 tab:
  - Iterates join instructions sequentially, each using pandas `merge`.
  - Validates presence of `left_on` in the current result and `right_on` in Sheet 2; otherwise logs warnings and skips.
  - Renames conflicting columns by applying suffix `_j{i}` where `i` is the join index.
  - Allows selective import of Sheet 2 columns when `select_columns_from_right` is provided; otherwise imports the entire Sheet 2 dataset.
  - Provides informational messages through `st.info` summarizing each successful join.

### Filter Application
- `apply_row_filters` sequentially evaluates filter expressions against a DataFrame:
  - First attempts `DataFrame.query`.
  - On `SyntaxError` or `NameError`, falls back to `eval` with boolean masking.
  - On `TypeError`, identifies likely numeric columns via `_get_col_from_expr`, coerces to numeric values, and retries.
  - Records before/after row counts and status for each filter, returning both the filtered DataFrame and a telemetry list.
  - Errors are surfaced via `st.error` while preserving prior filters’ results.

### Mode-specific Behavior
- **Merge & Filter Multiple Files**:
  - Adds a `date` column (today’s date) to each Sheet 1 tab.
  - Applies the full pipeline per tab, storing results in `st.session_state["final_results"]`.
  - Aggregates filter telemetry into `st.session_state["all_filter_info"]`.
  - Presents raw previews for each Sheet 1 tab, plus final DataFrames via expanders.
  - Offers Streamlit forms to append join and filter rules for the next run within the ongoing session.

- **Process Single File**:
  - Loads all uploaded data files, concatenating them via `pd.concat`.
  - Applies column selection once on the consolidated DataFrame.
  - If filters exist, evaluates each individually on a copy of the processed DataFrame, storing per-filter outputs under `output_sheet_name`.
  - Persists results in `st.session_state["single_file_results"]` and telemetry in `st.session_state["single_file_filter_info"]`.

### Export
- Uses `pd.ExcelWriter` with `openpyxl` to emit Excel downloads:
  - Multi-file mode supplies `Final_Report.xlsx` with sanitized sheet names limited to 31 characters.
  - Single-file mode emits `Processed_File.xlsx`, one sheet per filter result.
  - Downloads stream from `io.BytesIO` to avoid filesystem writes.

## Non-Functional Requirements
- **Usability**: Streamlit widgets partition workflows clearly; progress and warnings are displayed inline.
  - Preview tables limited to the first 200 rows to maintain responsiveness.
- **Reliability**: Defensive checks skip invalid configuration sections rather than raising runtime exceptions, ensuring the UI remains responsive.
- **Performance**: Suitable for moderate-sized spreadsheets. Large merges may be costly but necessary for pandas operations.
- **Maintainability**: Centralized helper functions allow future extensions (e.g., additional transformation steps) without duplicating logic.

## Constraints & Assumptions
- All configuration sheet names and column headers adhere to expected spellings.
- Join operations assume Sheet 2 is the right-hand source, though configuration fields still expose `left_sheet/right_sheet` to support future generalization.
- Filters assume pandas query syntax; complex expressions may require backticks or explicit type casting handled by fallback logic.

## Acceptance Criteria
- Launching the app and uploading valid datasets produces downloadable Excel files containing the merged and filtered data as defined by the configuration workbook.
- Missing columns are called out via UI warnings while still producing placeholder columns in the output.
- Join errors do not crash the app; they produce warnings and allow remaining processing steps to continue.
- Filter telemetry is accessible via the UI (JSON block per sheet or filter).
- Manual configuration forms successfully augment in-memory rules for subsequent runs within the same session.

This specification serves as the reference for maintaining behavior parity during feature additions or refactors.