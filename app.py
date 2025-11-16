import streamlit as st
import pandas as pd
import re
from io import BytesIO

# ---------------- Column definitions ----------------
sheet1_cols = {
    "S. No.": ["s no", "serial", "sr no", "s.#", "s. #", "S.#", "S. #"],
    "Valuing Branch": ["valuing branch", "valuing", "branch name"],
    "Date of Valuation / Date": ["date of valuation", "valuation date", "date"],
    "Customer/Customer Name": ["customer", "customer name", "client", "client name"],
    "Size (Rs. M)/Size Rs.": ["size", "size rs", "amount", "rs m", "value", "size m", "amount rs"]
}

sheet2_cols = {
    "S. No.": ["s no", "serial", "sr no", "s.#", "s. #", "S.#", "S. #"],
    "Name Of Bank & Branch To Which Report Submitted": ["bank", "branch", "submitted"],
    "Geographic Segment": ["Geographic","Segment","Geographic Segment", "geographic", "segment", "Geo", "Segm"],
    "Asset Class": ["Asset","Class","Asset Class", "asset class", "asset","class"],
    "Commodity Code": ["Commodity", "Code","Commodity Code", "commodity code", "Commodity","code"]
}

sheet3_cols = {
    "S. No.": ["s no", "serial", "sr no", "s.#", "s. #", "S.#", "S. #"],
    "Surveying Team Member(S)": ["surveying team", "survey team", "survey member"],
    "Data Collecting Team Member(S)": ["data collecting", "data team"],
    "Supervising  Signing Team  Member(S)": ["supervising", "signing", "supervisor"]
}

# ---------------- Helper functions ----------------
def normalize(text):
    text = str(text).lower()
    text = re.sub(r"[^a-z0-9 ]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text

def find_header_row(df, required_dict):
    for i, row in df.iterrows():
        row_text = [normalize(str(x)) for x in row]
        match_count = 0
        for tokens in required_dict.values():
            if any(token in cell for cell in row_text for token in tokens):
                match_count += 1
        if match_count >= len(required_dict) // 2:
            return i
    return 0

def match_columns(df, required_dict):
    if df.empty:
        return pd.DataFrame(columns=required_dict.keys())
    
    header_row_idx = find_header_row(df, required_dict)
    df.columns = df.iloc[header_row_idx]
    df = df.iloc[header_row_idx+1:].reset_index(drop=True)
    
    df_clean = {normalize(c): c for c in df.columns}
    matched = {}

    for final_col, possible_list in required_dict.items():
        for df_clean_name, df_original_name in df_clean.items():
            for token in possible_list:
                if token in df_clean_name:
                    matched[final_col] = df_original_name
                    break
            if final_col in matched:
                break

    new_df = pd.DataFrame()
    for col in required_dict.keys():
        if col in matched:
            new_df[col] = df[matched[col]]
        else:
            new_df[col] = ""
    return new_df

# ---------------- Streamlit UI ----------------
st.set_page_config(page_title="Excel Columns Extractor", layout="wide")
st.title("Excel Columns Extractor Web App")
st.write("Upload multiple Excel files (.xls or .xlsx) and get merged extracted columns.")

uploaded_files = st.file_uploader(
    "Choose Excel files",
    accept_multiple_files=True,
    type=['xls','xlsx']
)

if uploaded_files:
    df1 = pd.DataFrame(columns=sheet1_cols.keys())
    df2 = pd.DataFrame(columns=sheet2_cols.keys())
    df3 = pd.DataFrame(columns=sheet3_cols.keys())

    for uploaded_file in uploaded_files:
        try:
            excel = pd.ExcelFile(uploaded_file)
        except:
            st.warning(f"⚠️ Cannot read file: {uploaded_file.name}")
            continue

        for sheet in excel.sheet_names:
            try:
                df = pd.read_excel(uploaded_file, sheet_name=sheet, header=None)
            except:
                st.warning(f"⚠️ Cannot read sheet: {sheet} in {uploaded_file.name}")
                continue

            df1 = pd.concat([df1, match_columns(df, sheet1_cols)], ignore_index=True)
            df2 = pd.concat([df2, match_columns(df, sheet2_cols)], ignore_index=True)
            df3 = pd.concat([df3, match_columns(df, sheet3_cols)], ignore_index=True)

    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df1.to_excel(writer, sheet_name='Sheet1', index=False)
        df2.to_excel(writer, sheet_name='Sheet2', index=False)
        df3.to_excel(writer, sheet_name='Sheet3', index=False)
    output.seek(0)

    st.success("✅ Processing complete!")
    st.download_button(
        label="Download final_output.xlsx",
        data=output,
        file_name="final_output.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )