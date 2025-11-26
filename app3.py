import streamlit as st
import pandas as pd
import re
from io import BytesIO

st.set_page_config(page_title="Excel Validator", layout="wide")
st.title("📊 Automated Excel Validator & Auto-Fix Tool")

# ==============================================
# LEVEL VALIDATION MAP (FINAL RULES)
# ==============================================

LEVEL_MAP = {
    "Pre-Sessional English": "Pre-Sessional",
    "Foundation": "Undergraduate Foundation",
    "UG with Foundation": "Undergraduate",
    "Undergraduate": "Undergraduate",
    "UG Year One": "Undergraduate",
    "UG Top-Up": "Undergraduate",
    "Pre-Masters": "Postgraduate",
    "Postgraduate": "Postgraduate",
    "Masters Top-Up": "Postgraduate",
    "Masters in Research": "Postgraduate Research",
    "DBA": "Doctorate",
    "PhD": "Doctorate"
}

VALID_LEVEL_VALUES = set(LEVEL_MAP.values())

# ==============================================
# Helper functions
# ==============================================

def trim_dataframe(df):
    df = df.copy()
    for col in df.columns:
        if df[col].dtype == "object":
            df[col] = df[col].astype(str).str.replace(r"\s+", " ", regex=True).str.strip()
    return df

def normalize(text: str) -> str:
    return re.sub(r"[\W_]+", "", str(text).strip().lower())

def find_column(df, candidates):
    for col in df.columns:
        if normalize(col) in candidates or any(c in normalize(col) for c in candidates):
            return col
    return None

QUAL_PATTERN = r"^(msc|ma|mba|mphil|mres|meng|med|llm|pgcert|pgdip|pgce|ba|ba\(hons\)|bsc|bsc\(hons\)|beng|bed|foundation|certificate|diploma|llb)\b"

def is_valid_intake(v):
    if pd.isna(v): return True
    v = str(v).lower().strip()
    full = ["january","february","march","april","may","june","july","august",
            "september","october","november","december"]
    short = ["jan","feb","mar","apr","may","jun","jul","aug","sep","sept","oct","nov","dec"]
    return v in full or v in short

def is_valid_region(v):
    if pd.isna(v): return True
    return str(v).lower().strip() in ["england","scotland","wales","northern ireland"]

def is_valid_mode(v):
    if pd.isna(v): return True
    return str(v).lower().strip() == "on campus"


# ==============================================
# Upload file
# ==============================================

uploaded_file = st.file_uploader("📎 Upload Excel file", type=["xlsx","xls"])

if not uploaded_file:
    st.info("Upload the Excel file to continue.")
    st.stop()

raw_sheets = pd.read_excel(uploaded_file, sheet_name=None)
sheets = {sh: trim_dataframe(df) for sh, df in raw_sheets.items()}

st.success("File uploaded and cleaned successfully!")

# ==============================================
# Navigation
# ==============================================

page = st.sidebar.radio(
    "Navigate",
    [
        "Auto Column Validation",
        "Data Cleaning & Auto-Fix"
    ]
)

# =========================================================
#  PAGE 1 — AUTO COLUMN VALIDATION
# =========================================================

if page == "Auto Column Validation":
    st.header("🔍 Automatic Column-by-Column Validation")

    for sh, df in sheets.items():
        st.write(f"## 📄 Sheet: `{sh}`")

        for col in df.columns:
            errors_in_col = []
            col_n = normalize(col)

            # SERIAL NUMBER
            if col_n in ["slno","serialnumber","sno"]:
                try:
                    col_vals = df[col].astype("Int64")
                    expected = list(range(1, len(col_vals)+1))
                    actual = list(col_vals)
                    for i,(a,e) in enumerate(zip(actual, expected)):
                        if a != e:
                            errors_in_col.append((i,a,f"Expected {e}"))
                except:
                    for i,v in enumerate(df[col]):
                        errors_in_col.append((i,v,"Non numeric"))

            # COUNTRY
            if col_n == "country":
                for i,v in enumerate(df[col]):
                    if str(v).lower().strip() != "united kingdom":
                        errors_in_col.append((i,v,"Must be United Kingdom"))

            # INTAKE
            if col_n == "intake":
                for i,v in enumerate(df[col]):
                    if not is_valid_intake(v):
                        errors_in_col.append((i,v,"Invalid intake month"))

            # REGION
            if col_n == "region":
                for i,v in enumerate(df[col]):
                    if not is_valid_region(v):
                        errors_in_col.append((i,v,"Invalid region"))

            # MODE OF EDUCATION
            if col_n in ["modeofeducation"]:
                for i,v in enumerate(df[col]):
                    if not is_valid_mode(v):
                        errors_in_col.append((i,v,"Must be On campus"))

            # APPLICATION FEE
            if col_n == "applicationfee":
                for i,v in enumerate(df[col]):
                    if str(v).strip() != "0":
                        errors_in_col.append((i,v,"Must be 0"))

            # CREDIBILITY INTERVIEW
            if col_n in ["credibiltyinterview","credibilityinterview"]:
                for i,v in enumerate(df[col]):
                    if str(v).lower().strip() != "yes":
                        errors_in_col.append((i,v,"Must be Yes"))

            # COURSE (strict — ONLY when real column is exactly "Course" or " Course")
            if col_n == "course":
                for i,v in enumerate(df[col]):
                    if not re.match(QUAL_PATTERN, str(v).lower()):
                        errors_in_col.append((i,v,"Must begin with qualification"))
            
            # LEVEL
            if col_n == "level":
                for i,v in enumerate(df[col]):
                    if str(v).strip() not in VALID_LEVEL_VALUES:
                        errors_in_col.append((i,v,"Invalid Level — must match allowed mapping"))

            # DISPLAY RESULTS
            if errors_in_col:
                st.error(f"❗ Column `{col}` — {len(errors_in_col)} issues")
                err_df = pd.DataFrame([{
                    "Excel Row": idx+2,
                    "Value": val,
                    "Issue": issue
                } for idx,val,issue in errors_in_col])
                st.dataframe(err_df, use_container_width=True)
            else:
                st.success(f"✔ Column `{col}` OK")


# =========================================================
#  PAGE 2 — AUTO-FIX
# =========================================================

elif page == "Data Cleaning & Auto-Fix":
    st.header("🧹 Auto-Fix Incorrect Values")

    fixed_sheets = {}
    for sh, df in sheets.items():
        df2 = df.copy()

        # serial number fix
        serial_col = find_column(df2, ["slno","serialnumber","sno"])
        if serial_col:
            df2[serial_col] = range(1, len(df2)+1)

        # country
        country_col = find_column(df2, ["country"])
        if country_col:
            df2[country_col] = "United Kingdom"

        # credibility interview
        cred_col = find_column(df2, ["credibiltyinterview","credibilityinterview"])
        if cred_col:
            df2[cred_col] = "Yes"

        # fee
        fee_col = find_column(df2, ["applicationfee"])
        if fee_col:
            df2[fee_col] = "0"

        # level corrections
        lvl_col = find_column(df2, ["level"])
        if lvl_col:
            df2[lvl_col] = df2[lvl_col].apply(
                lambda v: v if str(v).strip() in VALID_LEVEL_VALUES else None
            )

        fixed_sheets[sh] = df2

    st.success("Auto-fix applied in memory!")

    selected_sheet = st.selectbox("Select sheet to edit", list(fixed_sheets.keys()))
    editor_df = st.data_editor(fixed_sheets[selected_sheet], use_container_width=True, num_rows="dynamic")
    fixed_sheets[selected_sheet] = editor_df

    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        for sh_name, df_out in fixed_sheets.items():
            df_out.to_excel(writer, sheet_name=sh_name, index=False)
    buffer.seek(0)

    st.download_button(
        "⬇️ Download corrected Excel file",
        buffer,
        "cleaned_data.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
