import streamlit as st
import pandas as pd
import io
from typing import List, Dict, Any, Optional

st.set_page_config(page_title="Config-driven Excel Merger", layout="wide")

# -------------------------
# Utility / IO functions
# -------------------------

def load_excel_file(uploaded_file) -> Dict[str, pd.DataFrame]:
    """Load an uploaded Excel file into a dict of DataFrames keyed by sheet name.

    Returns an empty dict if upload is None or invalid.
    """
    if uploaded_file is None:
        return {}
    
    file_name = uploaded_file.name
    if file_name.lower().endswith('.csv'):
        try:
            df = pd.read_csv(uploaded_file)
            # For CSV, treat the file as a single sheet named after the file
            return {file_name: df}
        except Exception as e:
            st.error(f"Failed to read CSV file: {e}")
            return {}
    else: # Handle Excel files
        try:
            # engine left to pandas to choose (openpyxl for .xlsx)
            xls = pd.read_excel(uploaded_file, sheet_name=None)
            if not xls:
                st.error("The uploaded Excel file contains no sheets.")
                return {}
            return xls
        except ValueError as e:
            if "Sheet name is an empty list" in str(e):
                st.error("The uploaded Excel file contains no sheets.")
            else:
                st.error(f"Failed to read Excel file: {e}")
            return {}
        except Exception as e:
            st.error(f"Failed to read Excel file: {e}")
            return {}


# -------------------------
# Configuration parsing
# -------------------------

def parse_config(config_xls: Dict[str, pd.DataFrame]) -> Dict[str, Any]:
    """Parse expected configuration sheets into a normalized dict.

    Expected sheets (all optional):
      - columns_to_select: cols: sheet_name, column_name (one per row), or wide format where first column is sheet1 cols, second column sheet2 cols
      - join_conditions: columns: left_on,right_on,how (optional), left_sheet,right_sheet, select_columns_from_right (optional semicolon-separated)
      - add_columns_from_sheet2: (optional, alternative to join_conditions) mapping rules
      - row_filters: filter_id, expression, apply_by_default (True/False)

    This parser is intentionally permissive, with fallbacks.
    """
    cfg = {
        "columns_to_select": {"sheet1": [], "sheet2": []}, # Can be list of strings or dicts
        "join_conditions": [],
        "row_filters": [],
    }

    # columns_to_select
    if "columns_to_select" in config_xls:
        df = config_xls["columns_to_select"].copy()
        # try to support two-column wide format: sheet1_col, sheet2_col
        if df.shape[1] >= 2 and "sheet1" not in df.columns and "sheet2" not in df.columns:
            df.columns = ["sheet1", "sheet2"] + list(df.columns[2:])

        for sheet in ["sheet1", "sheet2"]:
            if sheet in df.columns:
                if "default_value" in df.columns:
                    # New format: dicts with name and default_value
                    cols = []
                    for _, row in df.iterrows():
                        if pd.notna(row[sheet]):
                            col_def = {"name": str(row[sheet])}
                            if pd.notna(row["default_value"]):
                                col_def["default_value"] = row["default_value"]
                            cols.append(col_def)
                    cfg["columns_to_select"][sheet] = cols
                else:
                    # Old format: list of strings
                    cfg["columns_to_select"][sheet] = [{"name": c} for c in df[sheet].dropna().astype(str).tolist()]

        # alternate single-column with sheet name included
        if len(cfg["columns_to_select"]["sheet1"]) == 0 and "column_name" in df.columns and "sheet_name" in df.columns:
            for sheet in ["sheet1", "sheet2"]:
                sheet_df = df[df["sheet_name"] == sheet]
                cfg["columns_to_select"][sheet] = [{"name": str(c)} for c in sheet_df["column_name"].dropna().tolist()]

    # join_conditions
    if "join_conditions" in config_xls:
        df = config_xls["join_conditions"].copy()
        for _, r in df.iterrows():
            left_sheet = str(r.get("left_sheet", "sheet1")).strip()
            right_sheet = str(r.get("right_sheet", "sheet2")).strip()
            left_on = r.get("left_on")
            right_on = r.get("right_on")
            how = str(r.get("how", "left")).strip()
            select_cols = r.get("select_columns_from_right")
            if pd.isna(left_on) or pd.isna(right_on):
                continue
            select_cols_list = []
            if isinstance(select_cols, str) and select_cols.strip():
                # semicolon or comma separated
                select_cols_list = [c.strip() for c in re_split(select_cols)]
            cfg["join_conditions"].append({
                "left_sheet": left_sheet,
                "right_sheet": right_sheet,
                "left_on": left_on,
                "right_on": right_on,
                "how": how,
                "select_columns_from_right": select_cols_list
            })

    # row_filters
    if "row_filters" in config_xls:
        df = config_xls["row_filters"].copy()
        for _, r in df.iterrows():
            fid = r.get("filter_id") or r.get("id") or "filter_" + str(_)
            expr = r.get("expression")
            apply_by_default = r.get("apply_by_default", True)
            output_sheet_name = r.get("output_sheet_name")
            if pd.isna(expr):
                continue
            cfg["row_filters"].append({
                "id": str(fid),
                "expression": str(expr),
                "apply_by_default": bool(apply_by_default),
                # If no output sheet name, use the filter ID
                "output_sheet_name": str(output_sheet_name) if pd.notna(output_sheet_name) else str(fid)
            })

    return cfg


# small helper to split comma/semicolon
def re_split(s: str) -> List[str]:
    return [token.strip() for token in (s.replace(";", ",").split(",")) if token.strip()]


# -------------------------
# Core processing functions
# -------------------------


def select_columns_from_sheet(df: pd.DataFrame, columns_config: List[Dict[str, Any]]) -> pd.DataFrame:
    """Select a list of columns from df; if a column is missing, leave a placeholder column with NaN and record error.
    Returns a new DataFrame (copy).
    """
    column_names = [c["name"] for c in columns_config]
    missing = [c for c in column_names if c not in df.columns]
    if missing:
        st.warning(f"Missing columns from input — adding placeholder columns for: {missing}")

    # Build a dict of column data (existing columns copied, missing columns filled NaN)
    data = {}
    for col_def in columns_config:
        col_name = col_def["name"]
        if col_name in df.columns:
            data[col_name] = df[col_name]
        else:
            default_value = col_def.get("default_value", pd.NA)
            if pd.isna(default_value):
                data[col_name] = pd.Series([pd.NA] * len(df))
            else:
                data[col_name] = default_value
    return pd.DataFrame(data)


def execute_joins(base_df: pd.DataFrame, sheet2: pd.DataFrame, join_cfgs: List[Dict[str, Any]]) -> pd.DataFrame:
    """Perform merges as defined in join_cfgs. Multiple join rules will be applied sequentially.

    Each join_cfg should have: left_on, right_on, how (left/inner/right/outer), select_columns_from_right (list).
    """
    result = base_df.copy()
    for i, jc in enumerate(join_cfgs):
        left_on = jc["left_on"]
        right_on = jc["right_on"]
        how = jc.get("how", "left")
        selected = jc.get("select_columns_from_right", [])

        # rename right selected columns to avoid conflicts unless user provided suffixes
        right_subset = sheet2.copy()
        # Ensure right_on exists
        if right_on not in right_subset.columns:
            st.warning(f"Join rule {i}: right_on column '{right_on}' not in Sheet2; skipping this join.")
            continue
        if left_on not in result.columns:
            st.warning(f"Join rule {i}: left_on column '{left_on}' not in Sheet1 (result); skipping this join.")
            continue

        # create a unique suffix for this join to avoid collisions
        suffix = f"_j{i}"

        # If select list is empty, bring all columns (except right_on) — but that's potentially large
        if selected:
            right_cols = [right_on] + [c for c in selected if c in right_subset.columns]
            missing = [c for c in selected if c not in right_subset.columns]
            if missing:
                st.warning(f"Join rule {i}: some requested right columns are missing: {missing}")
            right_subset = right_subset[right_cols]
        else:
            # include all columns but right_on
            right_subset = right_subset.copy()

        # perform merge
        try:
            # suffixes ensure we don't overwrite left columns
            merged = result.merge(right_subset, left_on=left_on, right_on=right_on, how=how, suffixes=("", suffix))
            result = merged
            st.info(f"Applied join rule {i}: left '{left_on}' with right '{right_on}' using how='{how}'")
        except Exception as e:
            st.error(f"Join rule {i} failed: {e}")

    return result


def _get_col_from_expr(expr: str) -> Optional[str]:
    """A simple regex-based parser to extract the first column-like name from a query expression."""
    # This regex looks for a word (potentially in backticks) that is followed by a comparison operator
    # It's a heuristic and may not cover all edge cases, but works for "col > val", "`col name` == 'val'", etc.
    match = re.search(r"[`]?([\w\s]+)[`]?\s*(?:[<>=!]=?|!=)", expr)
    if match:
        return match.group(1)
    return None

import re

def apply_row_filters(df: pd.DataFrame, filters: List[Dict[str, Any]]) -> (pd.DataFrame, List[Dict[str, Any]]):
    """Apply a sequence of filter expressions to df. For safety, we attempt to use DataFrame.query.

    Returns the filtered DataFrame and a list of applied filters (with statuses).
    """
    applied = []
    result = df.copy()
    for f in filters:
        expr = f.get("expression")
        fid = f.get("id")
        try:
            # First, try using the faster df.query() method
            before_count = len(result)
            filtered = result.query(expr)
            after_count = len(filtered)
            applied.append({"id": fid, "expression": expr, "before": before_count, "after": after_count, "status": "ok"})
            result = filtered
        except (SyntaxError, NameError) as query_error:
            # If query fails due to syntax (e.g., spaces in names not backticked, or complex ops), fallback to eval
            st.warning(f"Filter '{fid}' has complex syntax. Falling back to a more flexible evaluation method. Original error: {query_error}")
            try:
                before_count = len(result)
                result = result[result.eval(expr)]
                after_count = len(result)
                applied.append({"id": fid, "expression": expr, "before": before_count, "after": after_count, "status": "ok (fallback eval)"})
            except Exception as eval_error:
                applied.append({"id": fid, "expression": expr, "before": len(result), "after": None, "status": f"error: {eval_error}"})
                st.error(f"Filter '{fid}' failed on both query and eval attempts: {eval_error}")
        except TypeError as type_error:
            st.warning(f"Filter '{fid}' failed with a data type error: {type_error}. Attempting to fix and retry.")
            # Try to find column and coerce to numeric
            col_to_fix = _get_col_from_expr(expr)
            if col_to_fix and col_to_fix in result.columns:
                st.info(f"Attempting to convert column '{col_to_fix}' to a numeric type for filtering.")
                result[col_to_fix] = pd.to_numeric(result[col_to_fix], errors='coerce')
                try:
                    # Retry the query
                    before_count = len(result)
                    result = result.query(expr)
                    after_count = len(result)
                    applied.append({"id": fid, "expression": expr, "before": before_count, "after": after_count, "status": "ok (coerced type)"})
                except Exception as retry_error:
                    applied.append({"id": fid, "expression": expr, "before": len(result), "after": None, "status": f"error after type coercion: {retry_error}"})
                    st.error(f"Filter '{fid}' failed even after attempting to fix data types: {retry_error}")
            else:
                applied.append({"id": fid, "expression": expr, "before": len(result), "after": None, "status": f"error: {type_error} (could not fix)"})
                st.error(f"Filter '{fid}' failed with a data type error and the column could not be automatically identified to fix.")
        except Exception as general_error:
            applied.append({"id": fid, "expression": expr, "before": len(result), "after": None, "status": f"error: {general_error}"})
            st.error(f"Filter '{fid}' failed: {general_error}")
    return result, applied


# -------------------------
# Streamlit UI
# -------------------------

import json
import base64
import re
st.sidebar.title("Select Mode")
app_mode = st.sidebar.radio(
    "Choose the operation",
    ("Merge & Filter Multiple Files", "Process Single File")
)

if app_mode == "Merge & Filter Multiple Files":
    st.title("Config-driven Excel merge & filter tool")
    st.markdown(
        """
        Upload two Excel files (Sheet 1 and Sheet 2) and a configuration Excel file. The configuration controls which columns
        to select from each sheet, how to join data from Sheet 2 into Sheet 3, and which filters to apply.

        The workflow is fully data-driven — change the config file to change processing rules without editing code.
        """
    )

    col1, col2, col3 = st.columns(3)
    with col1:
        uploaded_sheet1 = st.file_uploader("Upload Sheet 1 (Excel or CSV)", type=["xlsx", "xls", "csv"], key="u1")
    with col2:
        uploaded_sheet2 = st.file_uploader("Upload Sheet 2 (Excel or CSV)", type=["xlsx", "xls", "csv"], key="u2")
    with col3:
        uploaded_config = st.file_uploader("Upload Configuration (Excel or CSV)", type=["xlsx", "xls", "csv"], key="cfg")

    sheet1_xls = load_excel_file(uploaded_sheet1)
    sheet2_xls = load_excel_file(uploaded_sheet2)
    config_xls = load_excel_file(uploaded_config)

    if sheet2_xls:
        sheet2_name = st.selectbox("Choose sheet from uploaded Sheet2 file", options=list(sheet2_xls.keys()))
        df_sheet2 = sheet2_xls[sheet2_name]
    else:
        sheet2_name = None
        df_sheet2 = pd.DataFrame()

    # Parse config into in-memory structure
    if config_xls:
        cfg = parse_config(config_xls)
        st.success("Configuration parsed")
    else:
        cfg = {"columns_to_select": {"sheet1": [], "sheet2": []}, "join_conditions": [], "row_filters": []}
        st.info("No configuration uploaded yet — you can use UI overrides below.")

    # Show previews of uploaded raw sheets
    st.header("Raw data previews")
    st.subheader("Sheet 1 (raw) - First 200 rows of each sheet")
    if sheet1_xls:
        for sheet_name, df_sheet1 in sheet1_xls.items():
            st.write(f"**{sheet_name}**")
            st.dataframe(df_sheet1.head(200))
    else:
        st.info("No Sheet 1 uploaded")

    st.subheader("Sheet 2 (raw) - First 200 rows")
    if not df_sheet2.empty:
        st.dataframe(df_sheet2.head(200))
    else:
        st.info("No Sheet 2 uploaded")

    st.header("Process and Download")

    if not sheet1_xls or df_sheet2.empty or not config_xls:
        st.warning("Please upload Sheet 1, Sheet 2, and a Configuration file to proceed.")
    else:
        if st.button("Generate Final Report", key="generate_report"):
            with st.spinner("Processing..."):
                final_results = {}
                all_filter_info = {}

                for sheet_name, df_sheet1 in sheet1_xls.items():
                    st.info(f"Processing sheet: {sheet_name}")

                    # Add today's date column to each sheet from Sheet 1
                    df_sheet1 = df_sheet1.copy()
                    df_sheet1['date'] = pd.to_datetime('today').date()

                    # Step 1: Select columns from Sheet 1
                    s1_cols = cfg.get("columns_to_select", {}).get("sheet1", [])
                    if not s1_cols:
                        st.warning(f"No columns configured for Sheet 1. Using all columns for sheet '{sheet_name}'.")
                        s1_cols = [{"name": c} for c in df_sheet1.columns.tolist()]
                    
                    s3_df = select_columns_from_sheet(df_sheet1, s1_cols)

                    # Step 2: Execute joins
                    join_conditions = cfg.get("join_conditions", [])
                    if join_conditions:
                        s3_df = execute_joins(s3_df, df_sheet2, join_conditions)

                    # Step 3: Apply row filters
                    filters_to_apply = [f for f in cfg.get("row_filters", []) if f.get("apply_by_default", True)]
                    if filters_to_apply:
                        s3_df, applied_info = apply_row_filters(s3_df, filters_to_apply)
                        all_filter_info[sheet_name] = applied_info
                    
                    final_results[sheet_name] = s3_df

                st.session_state['final_results'] = final_results
                st.session_state['all_filter_info'] = all_filter_info
                st.success("Report generated successfully!")

    if 'final_results' in st.session_state:
        st.subheader("Final Report Preview")
        final_results = st.session_state['final_results']
        for sheet_name, final_df in final_results.items():
            with st.expander(f"Preview for '{sheet_name}'"):
                st.dataframe(final_df.head(500))

        if 'all_filter_info' in st.session_state and st.session_state['all_filter_info']:
            st.write("Filter application details:")
            st.json(st.session_state.get("all_filter_info", {}))

        # Allow user to add manual join/filter rules to the config before running
        with st.expander("View or Modify Configuration for Next Run"):
            st.subheader("Join Rules")
            if cfg.get("join_conditions"):
                st.write(cfg["join_conditions"])
            
            with st.form("manual_join_form"):
                st.write("Add another join rule for next time:")
                left_on_manual = st.text_input("Left key (column in Sheet 3)")
                right_on_manual = st.text_input("Right key (column in Sheet 2)")
                how_manual = st.selectbox("Join type", options=["left", "inner", "right", "outer"], index=0)
                add_cols_manual = st.text_input("Columns from Sheet 2 to bring in (comma-separated). Leave blank for all.")
                submitted_join = st.form_submit_button("Add Join Rule")
                if submitted_join and left_on_manual and right_on_manual:
                    sel_cols = re_split(add_cols_manual) if add_cols_manual else []
                    cfg["join_conditions"].append({
                        "left_sheet": "sheet1", "right_sheet": "sheet2", "left_on": left_on_manual,
                        "right_on": right_on_manual, "how": how_manual, "select_columns_from_right": sel_cols
                    })
                    st.success("Manual join rule added to configuration for next run.")

            st.subheader("Filter Rules")
            if cfg.get("row_filters"):
                st.write(cfg.get("row_filters"))

            with st.form("manual_filter_form"):
                st.write("Add another filter rule for next time:")
                fid = st.text_input("Filter ID", value="f_manual")
                expr = st.text_input("Pandas query expression (e.g. `Amount > 50 and Status == 'Active'`)")
                default_apply = st.checkbox("Apply by default?", value=True)
                submitted_filter = st.form_submit_button("Add Filter Rule")
                if submitted_filter and expr.strip():
                    cfg["row_filters"].append({"id": fid, "expression": expr, "apply_by_default": default_apply})
                    st.success("Manual filter added to configuration for next run.")

    # -------------------------
    # Export
    # -------------------------

    st.header("Export Result")

    final_results = st.session_state.get('final_results')

    if final_results:
        to_excel = io.BytesIO()
        try:
            with pd.ExcelWriter(to_excel, engine="openpyxl") as writer:
                for sheet_name, final_df in final_results.items():
                    # Sanitize sheet name for Excel (max 31 chars, no invalid chars)
                    safe_sheet_name = re.sub(r'[\\/*?:\[\]]', '_', sheet_name)[:31]
                    final_df.to_excel(writer, index=False, sheet_name=safe_sheet_name)
            to_excel.seek(0)
            st.download_button(label="Download Final Report as Excel", data=to_excel, file_name="Final_Report.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        except Exception as e:
            st.error(f"Failed to create Excel file: {e}")
    else:
        st.info("No final dataframe available to export. Complete previous steps first.")

elif app_mode == "Process Single File":
    st.title("Single File Processor")
    st.markdown("Upload a data file and a configuration file to select columns and filter rows.")

    col1, col2 = st.columns(2)
    with col1:
        uploaded_data_files = st.file_uploader("Upload Data File(s) (CSV or Excel)", type=["xlsx", "xls", "csv"], key="single_data", accept_multiple_files=True)
    with col2:
        uploaded_config_file = st.file_uploader("Upload Configuration File", type=["xlsx", "xls", "csv"], key="single_config")

    if uploaded_data_files and uploaded_config_file:
        config_xls = load_excel_file(uploaded_config_file)

        if uploaded_data_files and config_xls:
            cfg = parse_config(config_xls)
            st.success("Configuration parsed successfully.")

            if st.button("Process File", key="process_single_file"):
                with st.spinner("Processing file..."):
                    all_dfs = []
                    for uploaded_file in uploaded_data_files:
                        st.info(f"Loading data from {uploaded_file.name}...")
                        loaded_sheets = load_excel_file(uploaded_file)
                        all_dfs.extend(loaded_sheets.values())

                    if not all_dfs:
                        st.warning("No data could be loaded from the uploaded files.")
                        st.stop()

                    st.info("Consolidating all loaded data...")
                    consolidated_df = pd.concat(all_dfs, ignore_index=True)

                    # Step 1: Select columns
                    cols_to_select = cfg.get("columns_to_select", {}).get("sheet1", [])
                    if not cols_to_select:
                        st.warning("No columns configured for selection. Using all columns from the first file.")
                        processed_df = consolidated_df.copy()
                    else:
                        processed_df = select_columns_from_sheet(consolidated_df, cols_to_select)

                    # Step 2: Apply row filters
                    filters_to_apply = [f for f in cfg.get("row_filters", []) if f.get("apply_by_default", True)]
                    filtered_results = {}
                    filter_info = {}

                    if filters_to_apply:
                        for f in filters_to_apply:
                            sheet_name = f.get("output_sheet_name", f["id"])
                            # Apply each filter to the original processed_df
                            filtered_df, applied_info = apply_row_filters(processed_df.copy(), [f])
                            filtered_results[sheet_name] = filtered_df
                            filter_info[sheet_name] = applied_info
                    else:
                        # If no filters, the result is just the column-selected DF
                        filtered_results["Processed_Data"] = processed_df
                    
                    # Store the dictionary of filtered dataframes
                    st.session_state['single_file_results'] = filtered_results
                    st.session_state['single_file_filter_info'] = filter_info
                    st.success("File processing complete!")

    if 'single_file_results' in st.session_state:
        st.subheader("Processed Data Preview")
        processed_results = st.session_state['single_file_results']
        for sheet_name, df in processed_results.items():
            with st.expander(f"Preview for '{sheet_name}'"):
                st.dataframe(df.head(500))
        
        st.header("Export Processed File")
        to_excel_single = io.BytesIO()
        try:
            with pd.ExcelWriter(to_excel_single, engine="openpyxl") as writer:
                for sheet_name, df in processed_results.items():
                    df.to_excel(writer, index=False, sheet_name=sheet_name)
            to_excel_single.seek(0)
            st.download_button(
                label="Download Processed File as Excel",
                data=to_excel_single,
                file_name="Processed_File.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        except Exception as e:
            st.error(f"Failed to create Excel file: {e}")
    else:
        st.info("Upload data and configuration files and click 'Process File' to see results.")

# -------------------------
# Export
# -------------------------

# -------------------------
# Additional notes and error handling
# -------------------------
st.markdown("---")
st.subheader("Notes & how to extend via configuration")
st.markdown(
    """
    - The configuration workbook supports these sheets: **columns_to_select**, **join_conditions**, **row_filters**.
    - **columns_to_select** can be a two-column layout (sheet1, sheet2) or a long-form with columns (sheet_name, column_name).
    - To provide a default value for a missing column in `sheet1`, add a `default_value` column.
    - **join_conditions** expected columns: left_sheet,right_sheet,left_on,right_on,how,select_columns_from_right.
    - **row_filters** expected columns: filter_id,expression,apply_by_default,output_sheet_name.

    To add new rules, update the configuration Excel and re-upload it — no code changes needed.

    Error handling behavior:
    - Missing columns are warned; placeholders (NaN) are added so downstream logic won't crash.
    - Join attempts that reference missing keys will be skipped with a warning.
    - Filters are executed via `DataFrame.query()`; invalid expressions will be reported and skipped.

    """
)

# End of file
