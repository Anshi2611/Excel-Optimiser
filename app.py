import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO

st.set_page_config(
    page_title="Final Category Generator",
    page_icon="📊",
    layout="wide"
)

st.title("FINAL CATEGORY GENERATOR")

uploaded_file = st.file_uploader(
    "Upload Excel File",
    type=["xlsx"]
)

@st.cache_data
def process_file(file_bytes):

    # Read excel
    df = pd.read_excel(
        BytesIO(file_bytes),
        engine="openpyxl"
    )

    # Find Resolution column anywhere in the file
    resolution_col = None

    for col in df.columns:

        col_text = str(col).strip().lower()

        if col_text == "resolution":
            resolution_col = col
            break

    # Fallback search
    if resolution_col is None:

        for col in df.columns:

            if "resolution" in str(col).strip().lower():
                resolution_col = col
                break

    if resolution_col is None:
        return None, None, f"Resolution column not found.\n\nTotal Columns Found: {len(df.columns)}\n\nColumns:\n{list(df.columns)}"

    resolution_text = (
        df[resolution_col]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
    )

    conditions = [
        resolution_text.str.startswith("enhancement"),
        resolution_text.str.startswith("master maintenance"),
        resolution_text.str.startswith("understanding issue"),
        resolution_text.str.startswith("production issue"),
        resolution_text.str.startswith("system configuration"),
        resolution_text.str.startswith("uat")
    ]

    choices = [
        "Enhancement",
        "Master Maintenance",
        "Other Requests",
        "Production issue",
        "System Configuration",
        "UAT Issue"
    ]

    df["FINAL CATEGORY"] = np.select(
        conditions,
        choices,
        default=""
    )

    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        df.to_excel(
            writer,
            index=False
        )

    output.seek(0)

    return df, output.getvalue(), None


if uploaded_file is not None:

    try:

        file_bytes = uploaded_file.read()

        with st.spinner("Processing Excel file..."):

            df, excel_bytes, error = process_file(file_bytes)

        if error:
            st.error(error)
            st.stop()

        st.success(
            f"Successfully processed {len(df):,} rows"
        )

        st.download_button(
            label="⬇️ Download Processed Excel",
            data=excel_bytes,
            file_name="Processed_Excel.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"Error: {str(e)}")