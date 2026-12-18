import sys
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

APP_FOLDER = Path(__file__).resolve().parent

import importlib.util

processor_spec = importlib.util.spec_from_file_location(
    "shift_roster_program",
    APP_FOLDER / "shift_roster_program.py",
)
processor_module = importlib.util.module_from_spec(processor_spec)
processor_spec.loader.exec_module(processor_module)
create_sample_input = processor_module.create_sample_input
process_input = processor_module.process_input


st.set_page_config(
    page_title="Shift Roster Excel Processor",
    page_icon="📅",
    layout="wide",
)

st.title("📅 Shift Roster Excel Processor")
st.write("Upload an employee master and monthly shift roster Excel file to generate the processed output workbook.")

with st.sidebar:
    st.header("Input Settings")
    uploaded_file = st.file_uploader(
        "Upload Input Excel",
        type=["xlsx", "xlsm"],
        help="Excel file must contain employee details and shift assignments.",
    )

    month_value = st.text_input(
        "Roster Month (optional)",
        placeholder="2026-10",
        help="Use YYYY-MM format when date headers are only day numbers or cannot be detected.",
    )

    st.divider()
    st.subheader("Excel Input Format")
    st.markdown(
        "**Employee master:** EID and Name are required; `MS Days`, `AS Days`, `NS Days`, `Mandatory Holiday`, and `# of DP` are optional.\n\n"
        "**Roster:** the first column must contain employee names; date columns contain `B`, `C`, `G`, `OFF`, `L`, or `H`."
    )

col1, col2 = st.columns([1, 3])
with col1:
    if st.button("Download Sample Input"):
        with tempfile.TemporaryDirectory() as temp_dir:
            sample_path = Path(temp_dir) / "sample_input_shift_roster.xlsx"
            create_sample_input(sample_path)
            sample_bytes = sample_path.read_bytes()
        st.download_button(
            "Save Sample Excel",
            data=sample_bytes,
            file_name="sample_input_shift_roster.xlsx",
            mime="application/vnd.openpyxl-officedocument.spreadsheetml.sheet",
            key="sample_download",
        )

if uploaded_file is not None:
    st.subheader("Uploaded File")
    st.success(f"Selected: **{uploaded_file.name}**")

    try:
        uploaded_file.seek(0)
        preview_workbook = load_workbook(uploaded_file, data_only=True)
        st.write("Sheets found:", ", ".join(preview_workbook.sheetnames))
    except Exception as exc:
        st.error(f"Could not read the Excel workbook: {exc}")

    if st.button("Process Excel", type="primary", use_container_width=True):
        from datetime import datetime

        month_hint = None
        if month_value.strip():
            try:
                month_hint = datetime.strptime(month_value.strip(), "%Y-%m").date()
            except ValueError:
                st.error("Roster Month must use YYYY-MM format, for example 2026-10.")
                st.stop()

        try:
            with tempfile.TemporaryDirectory() as temp_dir:
                temp_dir = Path(temp_dir)
                input_path = temp_dir / uploaded_file.name
                output_path = temp_dir / "processed_shift_roster.xlsx"

                uploaded_file.seek(0)
                input_path.write_bytes(uploaded_file.getvalue())

                process_input(input_path, output_path, month_hint)
                output_bytes = output_path.read_bytes()

                output_workbook = load_workbook(output_path, data_only=True)

            st.success("Excel processed successfully.")

            st.download_button(
                "⬇️ Download Processed Excel",
                data=output_bytes,
                file_name="processed_shift_roster.xlsx",
                mime="application/vnd.openpyxl-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

            preview_sheet = st.selectbox(
                "Preview Output Sheet",
                output_workbook.sheetnames,
            )

            preview_df = pd.read_excel(
                pd.io.common.BytesIO(output_bytes),
                sheet_name=preview_sheet,
            )
            st.dataframe(preview_df, use_container_width=True, hide_index=True)

            if "Invalid Entries" in output_workbook.sheetnames:
                invalid_df = pd.read_excel(
                    pd.io.common.BytesIO(output_bytes),
                    sheet_name="Invalid Entries",
                )
                st.warning(f"Found {len(invalid_df)} invalid or unrecognized roster entry(s).")

        except Exception as exc:
            st.error(f"Processing failed: {exc}")
else:
    st.info("Upload an Excel file to begin.")
