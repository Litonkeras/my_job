import io
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

st.set_page_config(
    page_title="Universal Monthly Progress Dashboard",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.title("📊 Universal Monthly Progress & Achievement Dashboard")
st.caption("যেকোনো শাখাভিত্তিক (Branch) বা ফিল্ড অফিসার/স্টাফভিত্তিক (Field Officer/Staff) Excel রিপোর্ট আপলোড করুন এবং আগের মাসের সাথে বর্তমান মাসের অগ্রগতি ও অর্জনের হার (%) দেখুন।")

with st.sidebar:
    st.header("📂 Data Input")
    uploaded_file = st.file_uploader(
        "Excel ফাইল আপলোড করুন (.xlsx / .xls)",
        type=["xlsx", "xls"]
    )
    st.markdown("---")
    st.markdown(
        "**সমর্থিত ফরম্যাটসমূহ:**\n"
        "1. **Branch-wise** (যেমন: `Total Monthly Progress Report.xlsx` — ৩৯ কলাম)\n"
        "2. **Field Officer / Staff-wise** (যেমন: `3.xlsx` — ২৭ কলাম)\n\n"
        "আপলোড করা ফাইলে যে কয়টি শাখা বা স্টাফ থাকবে, সবার তথ্যই স্বয়ংক্রিয়ভাবে ড্যাশবোর্ডে চলে আসবে।"
    )


def detect_and_parse_excel(file_obj, sheet_name):
    raw_df = pd.read_excel(file_obj, sheet_name=sheet_name, header=None)
    ncols = raw_df.shape[1]

    # Detect entity label (Branch vs Field officer Name)
    entity_label = "Branch / Staff"
    header_text = " ".join(
        str(v) for v in raw_df.iloc[:6, 0].dropna().tolist()
    ).lower()
    if "officer" in header_text or "staff" in header_text or "name" in header_text:
        entity_label = "Field Officer Name"
    elif "branch" in header_text:
        entity_label = "Branch"

    # Find first data row (where col 0 has a text name and col 1 is numeric)
    start_row = None
    for idx in range(len(raw_df)):
        val0 = raw_df.iloc[idx, 0]
        val1 = raw_df.iloc[idx, 1] if ncols > 1 else None
        if pd.notna(val0):
            s0 = str(val0).strip().lower()
            if s0 not in ("", "branch", "field officer name", "staff name", "nan", "total", "grand total"):
                if pd.notna(pd.to_numeric(val1, errors="coerce")):
                    start_row = idx
                    break

    if start_row is None:
        return None, entity_label, "Unknown"

    # Determine column mapping based on layout width
    # Layout A: Branch report (39 columns: 1..38)
    # Layout B: Field Officer report (27 columns: 1..26)
    if ncols >= 35:
        layout_type = "Branch Report (39 Columns)"
        col_map = {
            "Mem_Prev": 1, "Mem_Curr": 2, "Mem_In": 4, "Mem_Out": 5,
            "Sav_Prev": 7, "Sav_Curr": 8,
            "LoanOS_Prev": 10, "LoanOS_Curr": 11,
            "LoanNo_Prev": 13, "LoanNo_Curr": 14,
            "BorNo_Prev": 16, "BorNo_Curr": 17,
            "DueCurr_Amt_Prev": 20, "DueExp_Amt_Prev": 22, "DueTot_Amt_Prev": 24,
            "DueCurr_Amt_Curr": 26, "DueExp_Amt_Curr": 28, "DueTot_Amt_Curr": 30,
            "OTR_Curr": 37, "PAR_Curr": 38,
        }
    elif ncols >= 25:
        layout_type = "Field Officer / Staff Report (27 Columns)"
        col_map = {
            "Mem_Prev": 1, "Mem_Curr": 2, "Mem_In": 3, "Mem_Out": 4,
            "Sav_Prev": 5, "Sav_Curr": 6,
            "LoanOS_Prev": 7, "LoanOS_Curr": 8,
            "LoanNo_Prev": 9, "LoanNo_Curr": 10,
            "BorNo_Prev": 11, "BorNo_Curr": 12,
            "DueCurr_Amt_Prev": 14, "DueExp_Amt_Prev": 16, "DueTot_Amt_Prev": 18,
            "DueCurr_Amt_Curr": 20, "DueExp_Amt_Curr": 22, "DueTot_Amt_Curr": 24,
            "OTR_Curr": 25, "PAR_Curr": 26,
        }
    else:
        return None, entity_label, f"Unsupported ({ncols} Columns)"

    rows = []
    for i in range(start_row, len(raw_df)):
        row = raw_df.iloc[i]
        val0 = row[0]
