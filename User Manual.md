# User Manual

## Introduction
This manual walks through operating the Streamlit-based “Config-driven Excel Merger” application. The app enables analysts to merge, filter, and export Excel data using rule sets defined in a configuration workbook, removing the need for code changes.

## Launching the Application
1. Open a terminal in the project directory.
2. Activate your Python environment (if using one).
3. Run `streamlit run configure_Excel.py`.
4. A browser tab (typically `http://localhost:8501`) opens automatically with the app UI.

## Navigating the Interface
The sidebar hosts mode selection and file uploads:
- **Mode Selector**: Radio buttons allow choosing between “Merge & Filter Multiple Files” and “Process Single File”.
- **Upload Widgets**: Depending on mode, upload slots for Sheet 1, Sheet 2, configuration files, or data/config pairs become available.

Main panel sections include:
- Introductory guidelines.
- Raw data previews for verification.
- Process trigger buttons.
- Final report previews and download controls.
- Configuration forms for session-specific tweaks.
- Reference notes on configuration structure.

## Preparing Input Files
- Acceptable formats: `.xlsx`, `.xls`, `.csv`.
- Ensure column names in the data match configuration expectations exactly (case-sensitive).
- For CSVs, the filename becomes the sheet name; use descriptive names to avoid confusion.
- Configuration workbook should contain the `columns_to_select`, `join_conditions`, and `row_filters` sheets. Headers must align with documented schema.

## Merge & Filter Multiple Files Mode
1. Upload the Sheet 1 workbook in the first uploader. Multiple tabs are supported.
2. Upload the Sheet 2 workbook in the second uploader.
3. Upload the configuration workbook in the third uploader.
4. Select the relevant Sheet 2 tab from the dropdown.
5. Review raw data previews (first 200 rows) to confirm correct uploads.
6. Click **Generate Final Report**.
7. Monitor the status messages:
   - Each Sheet 1 tab processed triggers an info message.
   - Missing columns or non-existent join keys appear as warnings.
   - Successful joins log informative messages.
8. After processing, expand the “Final Report Preview” section to inspect each Sheet 1 tab’s output.
9. Review filter telemetry via the JSON block to confirm applied expressions and row counts.
10. Use **Download Final Report as Excel** to retrieve the combined workbook.

### Session Configuration Tweaks
- Expand “View or Modify Configuration for Next Run”.
- Inspect parsed join and filter rules displayed as Python lists.
- Use the join form to append additional rules (e.g., `CustomerID` matches).
- Use the filter form to add new query expressions (e.g., `Status == 'Active' and Amount > 1000`).
- Added rules persist only for the current Streamlit session.

## Process Single File Mode
1. Upload one or more data files (they will be concatenated).
2. Upload the configuration file.
3. Press **Process File**.
4. Observe loading messages for each file.
5. After processing, open each expander under “Processed Data Preview” to view filter-specific outputs.
6. Use **Download Processed File as Excel** to receive the multi-sheet result workbook.

### Filter Handling
- Each filter defined with `apply_by_default=True` generates its own output sheet using `output_sheet_name`. If unspecified, the filter ID is used.
- If no filters are active, the processed DataFrame is saved as `Processed_Data`.

## Error Handling & Troubleshooting
- **Missing Columns**: Warnings list missing columns. Placeholders (blank columns or defaults) still appear in outputs for continuity.
- **Join Skips**: If a join key is missing, the app logs a warning and continues. Review configuration spelling or ensure the key exists.
- **Filter Failures**: Query syntax errors trigger fallback evaluation or error messages. Use backticks for columns with spaces (e.g., `` `Order Amount` > 100 ``).
- **Empty Results**: If filters reduce rows to zero, downloads still include the sheet, highlighting that the filter removed all rows.

## Downloading Outputs
- Downloads rely on in-memory buffers; the files appear instantly in the browser.
- Sheet names are sanitized to comply with Excel’s character limitations.
- Re-running the processing steps overwrites prior results in `st.session_state`, ensuring downloads reflect the latest run.

## Session Management
- Streamlit reruns the script on user interactions. Stateful results are stored in `st.session_state`.
- To clear results, refresh the browser tab or restart the Streamlit server.

## Best Practices for End Users
- Validate configuration spreadsheets with a small sample dataset before scaling up.
- Keep configuration files under version control or shared storage for traceability.
- Provide consistent column naming conventions across Sheet 1 tabs to avoid repeated warnings.

Following this manual ensures smooth use of the configuration-driven merging pipeline and helps quickly diagnose common issues.