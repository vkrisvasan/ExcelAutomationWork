# Architecture Overview

## High-Level Design
The application is a single-page Streamlit app encapsulated in `configure_Excel.py`. It acts as a façade around pandas-based data transformations dictated by an external configuration workbook. All logic flows through a small set of composable helper functions, with the UI orchestrating which combination of those helpers execute.

## Layered Structure

### Presentation Layer (Streamlit UI)
- **Sidebar Controls**: Hosts mode selection (`st.sidebar.radio`) and file upload widgets tailored for each mode.
- **Main Panel**: Renders instructions, preview tables, configuration summaries, action buttons, and download controls.
- **Forms & Expanders**: Provide interactive sections for configuration inspection and temporary rule updates.

The UI layer communicates with the processing functions by collecting user inputs, storing processed outputs in `st.session_state`, and presenting both status updates and final dataframes.

### Configuration Layer
- `parse_config` standardizes configuration workbooks into Python dictionaries with predictable shapes.
- Supports multiple legacy layouts, ensuring compatibility with varying spreadsheet formats used by analysts.
- Responsible for returning safe defaults (empty lists) when configuration sheets are missing, enabling the rest of the pipeline to operate gracefully.

### Data Processing Layer
- `load_excel_file`: Abstracts file ingestion, returning `{sheet_name: DataFrame}` mappings irrespective of CSV or Excel origins. It forms the boundary between raw uploads and structured processing.
- `select_columns_from_sheet`: Aligns DataFrames with configuration-prescribed schemas, ensuring column order and default values while signaling missing columns.
- `execute_joins`: Applies sequential pandas merge operations, isolating join logic from UI concerns.
- `apply_row_filters`: Runs DataFrame queries sequentially, capturing telemetry for transparency.

Together, these functions define the deterministic pipeline executed in both operational modes.

### State Management
- Streamlit’s `st.session_state` acts as the application cache, storing processed datasets and filter metadata.
- Keys are namespaced (`final_results`, `all_filter_info`, `single_file_results`, `single_file_filter_info`) to prevent cross-mode leakage.
- Manual configuration adjustments update the in-memory `cfg` dictionary; those adjustments do not persist beyond the current session.

### Export Mechanism
- Uses `pd.ExcelWriter` with `openpyxl` to compile results into Excel files.
- Sheet names are sanitized before export to conform to Excel’s restrictions (no `\/:*?[]`, max 31 chars).
- Download buttons stream the workbook via `io.BytesIO`, ensuring no disk writes occur.

## External Dependencies & Integrations
- **Streamlit**: Handles front-end rendering, file upload storage, and download streaming.
- **Pandas**: Provides DataFrame structures, merging, filtering, concatenation, and Excel I/O.
- **Openpyxl**: Backend engine for Excel writing; automatically selected by pandas.
- **Python Standard Library**: `io` for in-memory buffers, `json` for telemetry display, `base64` for potential encoding, `re` for sheet name and configuration parsing.

No external services, databases, or APIs are accessed. The architecture is entirely self-contained.

## Data Flow Summaries

### Merge & Filter Multiple Files
1. Uploads → `load_excel_file` (Sheet 1, Sheet 2, Config).
2. `parse_config` → normalized rules.
3. For each Sheet 1 tab:
   - Add `date` column.
   - `select_columns_from_sheet` → base DataFrame.
   - `execute_joins` with Sheet 2 tab.
   - `apply_row_filters` (if enabled).
4. Store results and filter telemetry in session state.
5. Present previews and enable Excel export.

### Process Single File
1. Upload data files and config.
2. Aggregate all data via `load_excel_file` + `pd.concat`.
3. `select_columns_from_sheet` aligns schema.
4. Apply each filter individually, generating per-filter DataFrames.
5. Persist results and telemetry; provide previews and downloads.

## Design Rationale
- **Single File Implementation**: Consolidating logic in one module keeps deployment simple and avoids packaging overhead.
- **Configuration-driven**: Business rules reside in spreadsheets, allowing non-developers to adjust behavior.
- **Session-based State**: Streamlit reruns the script on widget interactions; session state maintains continuity across reruns.
- **Graceful Degradation**: Missing configurations or data mismatches log warnings instead of halting execution, important for exploratory data use.

## Extension Points
- Adding new processing stages involves inserting functions between selection and export steps, leveraging the existing DataFrame pipeline.
- Additional configuration sheets can be supported by extending `parse_config` to recognize new structures.
- Persisting manual configuration edits would require introducing a storage mechanism (e.g., writing back to files or hooking in a database) without altering the core pipeline.

This architecture emphasizes configurability, visibility into processing steps, and resilience against inconsistent data inputs.