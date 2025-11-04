# Flow of Control

## Application Startup
1. `streamlit.set_page_config` configures page metadata and layout.
2. Sidebar renders with `st.sidebar.title` and `st.sidebar.radio`, establishing mode selection.
3. Depending on the selected mode, the main panel initializes the appropriate layout, including upload widgets and descriptive text.

## Common Utility Flow
- Each uploaded file passes through `load_excel_file`, returning a dictionary of DataFrames keyed by sheet names (for CSV, the filename).
- Configuration workbooks, once available, are parsed by `parse_config`, producing normalized rule structures used in both modes.

## Merge & Filter Multiple Files Mode

### Preprocessing
1. Users upload Sheet 1, Sheet 2, and configuration files.
2. Sheet 2 tab selection via `st.selectbox` stores the active lookup table in `df_sheet2`.
3. Raw data previews display the first 200 rows of each Sheet 1 tab and the selected Sheet 2 tab.

### Processing Trigger
4. Clicking **Generate Final Report** wraps the execution in `st.spinner("Processing...")`, improving UX during heavy operations.

### Per-Sheet Loop
5. For each `(sheet_name, df_sheet1)` pair:
   - Log `st.info(f"Processing sheet: {sheet_name}")`.
   - Copy and append `date = pd.to_datetime('today').date()`.
   - Resolve Sheet 1 column configuration (`cfg["columns_to_select"]["sheet1"]`); default to all columns if missing.
   - Run `select_columns_from_sheet`, capturing warnings for missing columns.

6. Join Stage:
   - Retrieve `cfg["join_conditions"]`.
   - For each join rule:
     - Validate presence of `left_on` in current result and `right_on` in `df_sheet2`. Missing keys trigger warnings and skip the join.
     - Optionally trim Sheet 2 columns based on `select_columns_from_right`.
     - Merge using pandas `DataFrame.merge`, applying suffix `_j{i}`.
     - Log success via `st.info`.

7. Filter Stage:
   - Extract filters where `apply_by_default` is truthy.
   - Invoke `apply_row_filters` with the current DataFrame and filter list.
   - `apply_row_filters`:
     - Iterates each filter.
     - Attempts `query`, then `eval`, with type coercion fallback.
     - Collects telemetry (`before`, `after`, `status`) appended to `applied`.
     - Returns filtered DataFrame and telemetry list.
   - Store telemetry in `all_filter_info[sheet_name]`.

8. Store final DataFrame in `final_results[sheet_name]`.

### Post Processing
9. Persist dictionaries in `st.session_state`.
10. Render success message `st.success("Report generated successfully!")`.
11. Display processed DataFrames via expanders and filter telemetry via `st.json`.
12. Present manual configuration forms inside an expander for session-only rule augmentations.

### Export
13. If `st.session_state['final_results']` exists:
    - Create `io.BytesIO`.
    - Iterate results, sanitize sheet names, write to Excel via `pd.ExcelWriter`.
    - Provide download button labeled “Download Final Report as Excel”.
14. Errors during export surface `st.error`.

## Process Single File Mode

### Input Stage
1. Users upload one or more data files and a configuration file.
2. `load_excel_file` processes each dataset; `parse_config` structures rules.
3. Display success message when config parsed.

### Processing
4. On **Process File**:
   - Display spinner “Processing file...”.
   - Iterate uploaded data files:
     - Log `st.info(f"Loading data from {uploaded_file.name}...")`.
     - Fetch sheet dictionaries and extend `all_dfs` list with each sheet’s DataFrame.
   - If no DataFrames collected, show warning and halt using `st.stop()`.

5. Consolidation:
   - Concatenate `all_dfs` via `pd.concat(..., ignore_index=True)`.
   - Determine column selection rules; if absent, default to all columns and display warning.
   - Apply `select_columns_from_sheet` (if configured) to produce `processed_df`.

6. Filtering:
   - Extract default-on filters.
   - For each filter:
     - Determine `sheet_name = output_sheet_name or id`.
     - Call `apply_row_filters` on a copy of `processed_df` with `[filter]`.
     - Store resulting DataFrame in `filtered_results[sheet_name]`.
     - Record telemetry in `filter_info[sheet_name]`.
   - If no filters, set `filtered_results["Processed_Data"] = processed_df`.

7. Persist results in `st.session_state` and show completion message.

### Output & Export
8. Display processed DataFrames via expanders under “Processed Data Preview”.
9. Build Excel workbook `Processed_File.xlsx` in memory and expose download button.
10. Handle export errors with `st.error`.

## Session Cleanup & Notes
- Each rerun recomputes sections impacted by widget state; `st.session_state` maintains results until browser refresh or server restart.
- The bottom section renders static Markdown summarizing configuration capabilities and error handling to remind users of spreadsheet contract details.

By following this flow, the Streamlit app maintains a clear separation between user interactions and data processing while ensuring robustness against inconsistent inputs.