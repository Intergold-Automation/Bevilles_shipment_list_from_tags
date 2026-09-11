import io
import openpyxl
import pandas as pd
import streamlit as st
from processor import process_and_update_workbook

st.set_page_config(page_title="Shipment Reconciliation App", layout="wide")

st.title("Shipment Data Matcher & Reconciler")
st.caption("Matches (PO#, Style#) pairs from File B (CSV) into File A (Excel) preserving formatting and formulas.")

# --- File Upload Section ---
col1, col2 = st.columns(2)
with col1:
    target_file = st.file_uploader(
        "Upload File A (Target Excel File)",
        type=["xlsx", "xlsm"],
        help="The workbook containing the shipment list that needs to be updated.",
    )
with col2:
    source_file = st.file_uploader(
        "Upload File B (Reference CSV File)",
        type=["csv"],
        help="The raw CSV import file containing the reference data.",
    )

sheet_selection = None
if target_file:
    try:
        temp_wb = openpyxl.load_workbook(io.BytesIO(target_file.getvalue()), read_only=True)
        sheets = temp_wb.sheetnames
        default_index = sheets.index("Sheet1") if "Sheet1" in sheets else 0
        sheet_selection = st.selectbox("Select Sheet to Update in File A:", sheets, index=default_index)
        temp_wb.close()
    except Exception:
        pass

# --- Column & Row Mappings ---
with st.expander("Column & Row Configurations (Defaults are pre-configured)", expanded=False):
    st.markdown("##### File A (Target Excel)")
    fa_c1, fa_c2, fa_c3, fa_c4, fa_c5, fa_c6 = st.columns(6)
    with fa_c1:
        row_a_start = st.number_input("Start Row A", min_value=1, value=3, step=1)
    with fa_c2:
        col_a_po = st.text_input("PO Col (A)", value="I")
    with fa_c3:
        col_a_style = st.text_input("Style Col (A)", value="J")
    with fa_c4:
        col_a_k = st.text_input("Barcode Dest (A)", value="K")
    with fa_c5:
        col_a_l = st.text_input("Description Dest (A)", value="L")
    with fa_c6:
        col_a_f = st.text_input("Unit Cost Dest (A)", value="F")

    st.markdown("##### File B (Reference CSV)")
    fb_c1, fb_c2, fb_c3, fb_c4, fb_c5, fb_c6 = st.columns(6)
    with fb_c1:
        row_b_start = st.number_input("Start Row B", min_value=1, value=2, step=1)
    with fb_c2:
        col_b_po = st.text_input("PO Col (B)", value="Y")
    with fb_c3:
        col_b_style = st.text_input("Style Col (B)", value="AB")
    with fb_c4:
        col_b_ac = st.text_input("Barcode Col AC (B)", value="AC")
    with fb_c5:
        col_b_ad = st.text_input("Description Col AD (B)", value="AD")
    with fb_c6:
        col_b_al = st.text_input("Unit Cost Col AL (B)", value="AL")

st.divider()

# --- Execution Section ---
if st.button("Process and Update File A", type="primary"):
    if not target_file or not source_file:
        st.error("Please upload both File A (.xlsx / .xlsm) and File B (.csv) before continuing.")
    else:
        with st.spinner("Indexing File B CSV and writing matched rows into File A..."):
            try:
                processed_buffer, metrics, unmatched = process_and_update_workbook(
                    file_a_bytes=target_file.getvalue(),
                    file_b_bytes=source_file.getvalue(),
                    file_a_name=target_file.name,
                    start_row_a=int(row_a_start),
                    start_row_b=int(row_b_start),
                    col_a_po=col_a_po.strip(),
                    col_a_style=col_a_style.strip(),
                    col_a_dest_k=col_a_k.strip(),
                    col_a_dest_l=col_a_l.strip(),
                    col_a_dest_f=col_a_f.strip(),
                    col_b_po=col_b_po.strip(),
                    col_b_style=col_b_style.strip(),
                    col_b_ac=col_b_ac.strip(),
                    col_b_ad=col_b_ad.strip(),
                    col_b_al=col_b_al.strip(),
                    sheet_name_a=sheet_selection,
                )

                st.success("Reconciliation complete!")

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Rows Checked in File A", metrics["total_checked"])
                m2.metric("Matches Applied", metrics["matched"])
                m3.metric("Unmatched Rows", metrics["unmatched"])
                m4.metric("File B Duplicates Skipped", metrics["file_b_duplicates_skipped"])

                is_xlsm = target_file.name.lower().endswith(".xlsm")
                mime_type = (
                    "application/vnd.ms-excel.sheet.macroEnabled.12"
                    if is_xlsm
                    else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

                st.download_button(
                    label="Download Updated File A",
                    data=processed_buffer,
                    file_name=f"updated_{target_file.name}",
                    mime=mime_type,
                )

                if unmatched:
                    st.subheader("Unmatched Rows in File A")
                    st.dataframe(pd.DataFrame(unmatched), width='stretch')

            except Exception as ex:
                st.error(f"Error during processing: {ex}")