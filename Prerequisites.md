# Prerequisites

## Runtime Environment
- **Python Version**: 3.10 or later is recommended. Earlier versions may lack pandas or Streamlit compatibility fixes relied upon by the app.
- **Operating System**: Developed and tested on macOS, but the Streamlit-based workflow is OS-agnostic provided the Python stack installs cleanly.

## Python Dependencies
- `streamlit` powers the UI, session management, and download widgets.
- `pandas` handles spreadsheet ingestion, column shaping, DataFrame joins, filtering, and export.
- `openpyxl` is required indirectly by pandas to emit `.xlsx`.
- `numpy` may be pulled in by pandas; missing installation will surface as import errors during Streamlit launch.

Install dependencies with:
```bash
pip install streamlit pandas openpyxl
```
or, when a `requirements.txt` exists in this repo, run:
```bash
pip install -r requirements.txt
```

## Data Requirements
- **Sheet 1 workbook(s)**: May contain multiple tabs; each tab is processed independently in multi-file mode. Column names should match the configuration’s `sheet1` definitions.
- **Sheet 2 workbook**: Treated as lookup data. Users select a single tab per run. Keys referenced in join rules must exist in this sheet.
- **Configuration workbook**: Exposes sheets named `columns_to_select`, `join_conditions`, and `row_filters`. Wide and long formats are supported but column headers must be spelled as expected.
- **CSV Support**: CSV uploads are interpreted as single-sheet workbooks, keyed by filename.

## Resource Considerations
- All operations occur in memory. Very large spreadsheets may exhaust session memory, particularly with multiple simultaneous uploads or repeated concatenations in single-file mode.
- Pandas concatenation and merges operate eagerly; ensure the host machine has enough RAM for worst-case join expansions.

## Access & Permissions
- No external databases or APIs. The Streamlit process only needs read access to uploaded files and permission to create temporary in-memory buffers for downloads.
- Because the download buttons stream from `io.BytesIO`, no filesystem writes occur; the app runs safely in restricted environments.

## Development Tooling
- Launch from the project root to ensure relative imports resolve (though the current code is self-contained in a single file).
- Use `streamlit run configure_Excel.py` to start the UI; Streamlit auto-reloads on file edits.
- There are no automated unit tests; manual validation through the UI is the standard workflow.

## Optional Enhancements
- Provide sample configuration and data files in a `samples/` directory to accelerate onboarding.
- Configure a Python virtual environment (`python -m venv .venv && source .venv/bin/activate`) to isolate dependencies.

## Troubleshooting Checklist
1. **ModuleNotFoundError** on launch: verify dependencies installed in the active environment.
2. **Streamlit cannot decode file uploads**: confirm file extensions and that the files are valid Excel/CSV documents.
3. **Join failures**: check that `left_on` and `right_on` columns exist in Sheet 1 output and Sheet 2 data.
4. **Filter syntax issues**: ensure configuration expressions follow pandas `query` syntax or use backticks for spaces in column names.
5. **Download button disabled**: confirm that processing was triggered and `st.session_state` contains populated result dictionaries.

With these prerequisites satisfied, the Streamlit application should start successfully and accept configuration-driven Excel workflows out of the box.