import io
import re
import pandas as pd
import pdfplumber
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
st.caption("যেকোনো শাখাভিত্তিক (Branch) বা ফিল্ড অফিসার/স্টাফভিত্তিক (Field Officer/Staff) Excel অথবা PDF রিপোর্ট আপলোড করুন এবং আগের মাসের সাথে বর্তমান মাসের অগ্রগতি ও অর্জনের হার (%) দেখুন।")

with st.sidebar:
    st.header("📂 Data Input")
    uploaded_file = st.file_uploader(
        "Excel অথবা PDF ফাইল আপলোড করুন (.xlsx / .xls / .pdf)",
        type=["xlsx", "xls", "pdf"]
    )
    pdf_strategy = st.selectbox(
        "PDF টেবিল রিডিং মোড (কোনো কলাম বাদ পড়লে বদলে দেখুন)",
        ["Auto (Best Fit)", "Lines (Bordered Table)", "Text (Borderless/Merged)"],
        index=0
    )
    st.markdown("---")
    st.markdown(
        "**সমর্থিত ফরম্যাটসমূহ:**\n"
        "1. **Excel (.xlsx / .xls):** Branch-wise (৩৯ কলাম) অথবা Field Officer/Staff-wise (২৭ কলাম)\n"
        "2. **PDF (.pdf):** একই ধরনের টেবিলযুক্ত যেকোনো শাখা বা স্টাফ রিপোর্ট\n\n"
        "কোনো PDF-এর কলাম বাদ পড়লে বাম পাশের **PDF টেবিল রিডিং মোড** বদলে দিন অথবা নিচের **Raw Data Preview & Column Mapper** ব্যবহার করুন।"
    )


def clean_cell(val):
    if val is None:
        return None
    s = str(val).replace("\n", " ").replace(",", "").strip()
    if s in ("", "-", "—", "None", "nan", "NaN"):
        return None
    return s


def is_number_str(val):
    c = clean_cell(val)
    if c is None:
        return False
    c = c.replace("%", "")
    try:
        float(c)
        return True
    except ValueError:
        return False


def to_float(val):
    c = clean_cell(val)
    if c is None:
        return 0.0
    c = c.replace("%", "")
    v = pd.to_numeric(c, errors="coerce")
    return 0.0 if pd.isna(v) else float(v)


def split_merged_numeric_cells(row):
    """If pdfplumber merges two numbers in one cell like '119 2108532.64', split them safely."""
    out = []
    for idx, cell in enumerate(row):
        if idx == 0 or cell is None:
            out.append(cell)
            continue
        s = str(cell).replace("\n", " ").strip()
        # Only split if it strictly consists of multiple numeric tokens separated by whitespace
        tokens = s.split()
        if len(tokens) > 1 and all(is_number_str(t) for t in tokens):
            out.extend(tokens)
        else:
            out.append(cell)
    return out


def extract_df_from_pdf(pdf_file, strategy="Auto (Best Fit)"):
    settings_map = {
        "Lines (Bordered Table)": {
            "vertical_strategy": "lines",
            "horizontal_strategy": "lines",
            "snap_tolerance": 3,
            "join_tolerance": 3,
        },
        "Text (Borderless/Merged)": {
            "vertical_strategy": "text",
            "horizontal_strategy": "text",
            "snap_tolerance": 4,
            "text_x_tolerance": 2,
            "text_y_tolerance": 2,
        },
    }

    def run_extract(table_settings):
        all_rows = []
        max_cols = 0
        pdf_file.seek(0)
        with pdfplumber.open(pdf_file) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables(table_settings) if table_settings else page.extract_tables()
                for table in tables:
                    for row in table:
                        if row and any(cell is not None and str(cell).strip() != "" for cell in row):
                            cleaned_row = split_merged_numeric_cells(row)
                            all_rows.append(cleaned_row)
                            if len(cleaned_row) > max_cols:
                                max_cols = len(cleaned_row)
        if not all_rows:
            return None, 0
        normalized = [r + [None] * (max_cols - len(r)) for r in all_rows]
        return pd.DataFrame(normalized), max_cols

    if strategy == "Auto (Best Fit)":
        df_lines, cols_lines = run_extract(settings_map["Lines (Bordered Table)"])
        df_text, cols_text = run_extract(settings_map["Text (Borderless/Merged)"])
        # Pick whichever yields closer to expected 27 or 39 columns (and more columns overall if < 39)
        if df_lines is None:
            return df_text
        if df_text is None:
            return df_lines
        if cols_lines >= 25 and cols_lines >= cols_text:
            return df_lines
        if cols_text > cols_lines:
            return df_text
        return df_lines
    else:
        df_res, _ = run_extract(settings_map[strategy])
        return df_res


def get_default_col_map(ncols):
    if ncols >= 35:
        layout_type = f"Branch Report ({ncols} Columns)"
        col_map = {
            "Mem_Prev": 1, "Mem_Curr": 2, "Mem_In": 4, "Mem_Out": 5,
            "Sav_Prev": 7, "Sav_Curr": 8,
            "LoanOS_Prev": 10, "LoanOS_Curr": 11,
            "LoanNo_Prev": 13, "LoanNo_Curr": 14,
            "BorNo_Prev": 16, "BorNo_Curr": 17,
            "DueCurr_Amt_Prev": 20, "DueExp_Amt_Prev": 22, "DueTot_Amt_Prev": 24,
            "DueCurr_Amt_Curr": 26, "DueExp_Amt_Curr": 28, "DueTot_Amt_Curr": 30,
            "OTR_Curr": min(37, ncols - 2), "PAR_Curr": min(38, ncols - 1),
        }
    elif ncols >= 25:
        layout_type = f"Field Officer / Staff Report ({ncols} Columns)"
        col_map = {
            "Mem_Prev": 1, "Mem_Curr": 2, "Mem_In": 3, "Mem_Out": 4,
            "Sav_Prev": 5, "Sav_Curr": 6,
            "LoanOS_Prev": 7, "LoanOS_Curr": 8,
            "LoanNo_Prev": 9, "LoanNo_Curr": 10,
            "BorNo_Prev": 11, "BorNo_Curr": 12,
            "DueCurr_Amt_Prev": 14, "DueExp_Amt_Prev": 16, "DueTot_Amt_Prev": 18,
            "DueCurr_Amt_Curr": 20, "DueExp_Amt_Curr": 22, "DueTot_Amt_Curr": 24,
            "OTR_Curr": min(25, ncols - 2), "PAR_Curr": min(26, ncols - 1),
        }
    else:
        layout_type = f"Custom / Shifted ({ncols} Columns)"
        col_map = {
            "Mem_Prev": min(1, ncols - 1), "Mem_Curr": min(2, ncols - 1),
            "Mem_In": min(3, ncols - 1), "Mem_Out": min(4, ncols - 1),
            "Sav_Prev": min(5, ncols - 1), "Sav_Curr": min(6, ncols - 1),
            "LoanOS_Prev": min(7, ncols - 1), "LoanOS_Curr": min(8, ncols - 1),
            "LoanNo_Prev": min(9, ncols - 1), "LoanNo_Curr": min(10, ncols - 1),
            "BorNo_Prev": min(11, ncols - 1), "BorNo_Curr": min(12, ncols - 1),
            "DueCurr_Amt_Prev": min(14, ncols - 1), "DueExp_Amt_Prev": min(16, ncols - 1),
            "DueTot_Amt_Prev": min(18, ncols - 1),
            "DueCurr_Amt_Curr": min(20, ncols - 1), "DueExp_Amt_Curr": min(22, ncols - 1),
            "DueTot_Amt_Curr": min(24, ncols - 1),
            "OTR_Curr": max(0, ncols - 2), "PAR_Curr": max(0, ncols - 1),
        }
    return col_map, layout_type


def parse_raw_dataframe(raw_df, col_map=None):
    ncols = raw_df.shape[1]

    # Detect entity label (Branch vs Field officer Name)
    entity_label = "Branch / Staff"
    header_sample = raw_df.iloc[:min(8, len(raw_df)), 0].dropna().tolist()
    header_text = " ".join(str(v) for v in header_sample).lower()
    if "officer" in header_text or "staff" in header_text or "name" in header_text:
        entity_label = "Field Officer Name"
    elif "branch" in header_text:
        entity_label = "Branch"

    # Find first data row (where col 0 has a text name and at least 4 numeric columns follow)
    start_row = None
    for idx in range(len(raw_df)):
        val0 = raw_df.iloc[idx, 0]
        if pd.notna(val0):
            s0 = str(val0).strip().lower()
            if s0 not in ("", "branch", "field officer name", "staff name", "nan", "total", "grand total", "sub total", "subtotal"):
                num_count = sum(1 for c in range(1, min(10, ncols)) if is_number_str(raw_df.iloc[idx, c]))
                if num_count >= 3:
                    start_row = idx
                    break

    if start_row is None:
        return None, entity_label, "Unknown", {}

    default_map, layout_type = get_default_col_map(ncols)
    active_map = col_map if col_map is not None else default_map

    rows = []
    for i in range(start_row, len(raw_df)):
        row = raw_df.iloc[i]
        val0 = row[0]

        if pd.isna(val0) or str(val0).strip() == "":
            num_count = sum(1 for c in range(1, min(10, ncols)) if is_number_str(row[c]))
            if num_count >= 4:
                # Typically the TOTAL row
                break
            continue

        name_str = str(val0).replace("\n", " ").strip()
        if name_str == "" or name_str.upper() in ("TOTAL", "GRAND TOTAL", "SUB TOTAL", "SUBTOTAL"):
            break

        # Skip non-data footnote rows (like "*1", "*2")
        if sum(1 for c in range(1, min(10, ncols)) if is_number_str(row[c])) < 3:
            continue

        def num(key):
            c_idx = active_map.get(key, -1)
            if c_idx < 0 or c_idx >= len(row):
                return 0.0
            return to_float(row[c_idx])

        rows.append({
            entity_label: name_str,
            "Mem_Prev": num("Mem_Prev"),
            "Mem_Curr": num("Mem_Curr"),
            "Mem_In": num("Mem_In"),
            "Mem_Out": num("Mem_Out"),
            "Sav_Prev": num("Sav_Prev"),
            "Sav_Curr": num("Sav_Curr"),
            "LoanOS_Prev": num("LoanOS_Prev"),
            "LoanOS_Curr": num("LoanOS_Curr"),
            "LoanNo_Prev": num("LoanNo_Prev"),
            "LoanNo_Curr": num("LoanNo_Curr"),
            "BorNo_Prev": num("BorNo_Prev"),
            "BorNo_Curr": num("BorNo_Curr"),
            "DueCurr_Amt_Prev": num("DueCurr_Amt_Prev"),
            "DueExp_Amt_Prev": num("DueExp_Amt_Prev"),
            "DueTot_Amt_Prev": num("DueTot_Amt_Prev"),
            "DueCurr_Amt_Curr": num("DueCurr_Amt_Curr"),
            "DueExp_Amt_Curr": num("DueExp_Amt_Curr"),
            "DueTot_Amt_Curr": num("DueTot_Amt_Curr"),
            "OTR_Curr": num("OTR_Curr"),
            "PAR_Curr": num("PAR_Curr"),
        })

    return pd.DataFrame(rows), entity_label, layout_type, active_map


def pct_rate(curr, prev):
    if prev == 0:
        return 0.0
    return ((curr - prev) / prev) * 100.0


def style_change(val, reverse=False):
    if pd.isna(val) or val == 0:
        return ""
    if not reverse:
        if val > 0:
            return "background-color: #E6F4EA; color: #137333; font-weight: bold;"
        return "background-color: #FCE8E6; color: #C5221F; font-weight: bold;"
    else:
        if val < 0:
            return "background-color: #E6F4EA; color: #137333; font-weight: bold;"
        return "background-color: #FCE8E6; color: #C5221F; font-weight: bold;"


def build_excel_download(df, entity_label):
    wb = Workbook()
    ws = wb.active
    ws.title = "Dashboard"

    navy = "1B365D"
    teal = "2E6B62"
    border_c = "D0D7DE"
    thin = Side(style="thin", color=border_c)
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = [
        entity_label,
        "Mem Prev", "Mem Curr", "Mem Change", "Mem Rate (%)",
        "Savings Prev", "Savings Curr", "Sav Change", "Sav Rate (%)",
        "Loan OS Prev", "Loan OS Curr", "Loan Change", "Loan Rate (%)",
        "Bor Prev", "Bor Curr", "Bor Change", "Bor Rate (%)",
        "Due Prev", "Due Curr", "Due Change", "Due Rate (%)",
        "OTR Curr (%)", "PAR Curr (%)"
    ]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color=navy if col_idx <= 13 else teal, fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_all

    for r_idx, row in df.iterrows():
        excel_r = r_idx + 2
        vals = [
            row[entity_label],
            row["Mem_Prev"], row["Mem_Curr"], f"=C{excel_r}-B{excel_r}", f"=IFERROR((C{excel_r}-B{excel_r})/B{excel_r},0)",
            row["Sav_Prev"], row["Sav_Curr"], f"=G{excel_r}-F{excel_r}", f"=IFERROR((G{excel_r}-F{excel_r})/F{excel_r},0)",
            row["LoanOS_Prev"], row["LoanOS_Curr"], f"=K{excel_r}-J{excel_r}", f"=IFERROR((K{excel_r}-J{excel_r})/J{excel_r},0)",
            row["BorNo_Prev"], row["BorNo_Curr"], f"=O{excel_r}-N{excel_r}", f"=IFERROR((O{excel_r}-N{excel_r})/N{excel_r},0)",
            row["DueTot_Amt_Prev"], row["DueTot_Amt_Curr"], f"=S{excel_r}-R{excel_r}", f"=IFERROR((S{excel_r}-R{excel_r})/R{excel_r},0)",
            row["OTR_Curr"] / 100.0, row["PAR_Curr"] / 100.0
        ]
        ws.append(vals)
        for col_idx in range(1, len(vals) + 1):
            c = ws.cell(row=excel_r, column=col_idx)
            c.border = border_all
            if col_idx in (5, 9, 13, 17, 21):
                c.number_format = "+0.00%;-0.00%;0.00%"
            elif col_idx in (22, 23):
                c.number_format = "0.00%"
            elif col_idx > 1:
                c.number_format = "#,##0"

    last_data_r = len(df) + 1
    green_fill = PatternFill(start_color="E6F4EA", fill_type="solid")
    red_fill = PatternFill(start_color="FCE8E6", fill_type="solid")
    green_rule = CellIsRule(operator="greaterThan", formula=["0"], fill=green_fill, font=Font(color="137333", bold=True))
    red_rule = CellIsRule(operator="lessThan", formula=["0"], fill=red_fill, font=Font(color="C5221F", bold=True))

    for rng in [f"D2:E{last_data_r}", f"H2:I{last_data_r}", f"L2:M{last_data_r}", f"P2:Q{last_data_r}"]:
        ws.conditional_formatting.add(rng, green_rule)
        ws.conditional_formatting.add(rng, red_rule)

    ws.conditional_formatting.add(
        f"T2:U{last_data_r}",
        CellIsRule(operator="greaterThan", formula=["0"], fill=red_fill, font=Font(color="C5221F", bold=True))
    )
    ws.conditional_formatting.add(
        f"T2:U{last_data_r}",
        CellIsRule(operator="lessThan", formula=["0"], fill=green_fill, font=Font(color="137333", bold=True))
    )

    for col_idx in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 24 if col_idx == 1 else 14

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


if uploaded_file is not None:
    file_name_lower = uploaded_file.name.lower()

    if file_name_lower.endswith(".pdf"):
        raw_df = extract_df_from_pdf(uploaded_file, strategy=pdf_strategy)
        source_type = "PDF"
    else:
        xls = pd.ExcelFile(uploaded_file)
        sheet_choice = st.sidebar.selectbox("শিট নির্বাচন করুন (Select Sheet)", xls.sheet_names)
        raw_df = pd.read_excel(uploaded_file, sheet_name=sheet_choice, header=None)
        source_type = "Excel"

    if raw_df is None or raw_df.empty:
        st.error(f"এই {source_type} ফাইলে কোনো টেবিল ডেটা পাওয়া যায়নি। PDF হলে বাম পাশ থেকে **PDF টেবিল রিডিং মোড** পরিবর্তন করে দেখুন।")
    else:
        # Prepare default mapping and allow manual override for tricky PDFs
        default_map, default_layout = get_default_col_map(raw_df.shape[1])
        custom_map = None

        with st.expander("🔍 Raw Data Preview & Column Mapper (PDF-এ কোনো কলাম মিস হলে বা সরে গেলে এখান থেকে ঠিক করুন)", expanded=False):
            preview_df = raw_df.copy()
            preview_df.columns = [f"Col {i}" for i in range(raw_df.shape[1])]
            st.dataframe(preview_df.head(15), use_container_width=True)

            use_manual = st.checkbox("ম্যানুয়ালি কলাম নম্বর নির্বাচন করতে চাই (Manual Column Mapping)")
            if use_manual:
                col_options = list(range(raw_df.shape[1]))
                mc1, mc2, mc3, mc4 = st.columns(4)
                with mc1:
                    m_mem_p = st.number_input("Mem Prev (Col #)", 0, raw_df.shape[1]-1, default_map["Mem_Prev"])
                    m_mem_c = st.number_input("Mem Curr (Col #)", 0, raw_df.shape[1]-1, default_map["Mem_Curr"])
                    m_sav_p = st.number_input("Savings Prev (Col #)", 0, raw_df.shape[1]-1, default_map["Sav_Prev"])
                    m_sav_c = st.number_input("Savings Curr (Col #)", 0, raw_df.shape[1]-1, default_map["Sav_Curr"])
                with mc2:
                    m_ln_p = st.number_input("Loan OS Prev (Col #)", 0, raw_df.shape[1]-1, default_map["LoanOS_Prev"])
                    m_ln_c = st.number_input("Loan OS Curr (Col #)", 0, raw_df.shape[1]-1, default_map["LoanOS_Curr"])
                    m_bor_p = st.number_input("Borrower Prev (Col #)", 0, raw_df.shape[1]-1, default_map["BorNo_Prev"])
                    m_bor_c = st.number_input("Borrower Curr (Col #)", 0, raw_df.shape[1]-1, default_map["BorNo_Curr"])
                with mc3:
                    m_due_p = st.number_input("Total Due Prev (Col #)", 0, raw_df.shape[1]-1, default_map["DueTot_Amt_Prev"])
                    m_due_c = st.number_input("Total Due Curr (Col #)", 0, raw_df.shape[1]-1, default_map["DueTot_Amt_Curr"])
                with mc4:
                    m_otr = st.number_input("OTR Curr % (Col #)", 0, raw_df.shape[1]-1, default_map["OTR_Curr"])
                    m_par = st.number_input("PAR Curr % (Col #)", 0, raw_df.shape[1]-1, default_map["PAR_Curr"])

                custom_map = dict(default_map)
                custom_map.update({
                    "Mem_Prev": int(m_mem_p), "Mem_Curr": int(m_mem_c),
                    "Sav_Prev": int(m_sav_p), "Sav_Curr": int(m_sav_c),
                    "LoanOS_Prev": int(m_ln_p), "LoanOS_Curr": int(m_ln_c),
                    "BorNo_Prev": int(m_bor_p), "BorNo_Curr": int(m_bor_c),
                    "DueTot_Amt_Prev": int(m_due_p), "DueTot_Amt_Curr": int(m_due_c),
                    "OTR_Curr": int(m_otr), "PAR_Curr": int(m_par),
                })

        df, entity_label, layout_type, _ = parse_raw_dataframe(raw_df, col_map=custom_map)

        if df is None or df.empty:
            st.error(f"এই ফাইলে প্রত্যাশিত ফরম্যাটে ডেটা পাওয়া যায়নি ({source_type} | {layout_type})। উপরে Raw Data Preview দেখে সঠিক কলাম বা PDF মোড নির্বাচন করুন।")
        else:
            st.success(f"✅ সফলভাবে ডেটা লোড হয়েছে: **{source_type} | {layout_type}** | মোট **{len(df)}** জন/শাখার তথ্য পাওয়া গেছে।")

            # KPI Cards
            tot_mem_prev, tot_mem_curr = df["Mem_Prev"].sum(), df["Mem_Curr"].sum()
            tot_sav_prev, tot_sav_curr = df["Sav_Prev"].sum(), df["Sav_Curr"].sum()
            tot_loan_prev, tot_loan_curr = df["LoanOS_Prev"].sum(), df["LoanOS_Curr"].sum()
            tot_bor_prev, tot_bor_curr = df["BorNo_Prev"].sum(), df["BorNo_Curr"].sum()
            tot_due_prev, tot_due_curr = df["DueTot_Amt_Prev"].sum(), df["DueTot_Amt_Curr"].sum()
            avg_otr = df["OTR_Curr"].mean()
            avg_par = df["PAR_Curr"].mean()

            c1, c2, c3, c4, c5, c6 = st.columns(6)
            c1.metric("মোট সদস্য", f"{tot_mem_curr:,.0f}", f"{pct_rate(tot_mem_curr, tot_mem_prev):+.2f}%")
            c2.metric("সঞ্চয় স্থিতি", f"{tot_sav_curr:,.0f}", f"{pct_rate(tot_sav_curr, tot_sav_prev):+.2f}%")
            c3.metric("ঋণ স্থিতি", f"{tot_loan_curr:,.0f}", f"{pct_rate(tot_loan_curr, tot_loan_prev):+.2f}%")
            c4.metric("সক্রিয় ঋণগ্রহীতা", f"{tot_bor_curr:,.0f}", f"{pct_rate(tot_bor_curr, tot_bor_prev):+.2f}%")
            c5.metric("মোট বকেয়া", f"{tot_due_curr:,.0f}", f"{pct_rate(tot_due_curr, tot_due_prev):+.2f}%", delta_color="inverse")
            c6.metric("গড় OTR / PAR", f"{avg_otr:.2f}%", f"PAR: {avg_par:.2f}%", delta_color="off")

            st.markdown("---")

            # Table 1: Core Portfolio
            st.subheader(f"1. {entity_label} ভিত্তিক মূল অগ্রগতি (সদস্য, সঞ্চয় ও ঋণ স্থিতি)")
            t1 = pd.DataFrame({
                entity_label: df[entity_label],
                "Mem Prev": df["Mem_Prev"],
                "Mem Curr": df["Mem_Curr"],
                "Mem Change": df["Mem_Curr"] - df["Mem_Prev"],
                "Mem Rate (%)": df.apply(lambda r: pct_rate(r["Mem_Curr"], r["Mem_Prev"]), axis=1),
                "Sav Prev": df["Sav_Prev"],
                "Sav Curr": df["Sav_Curr"],
                "Sav Change": df["Sav_Curr"] - df["Sav_Prev"],
                "Sav Rate (%)": df.apply(lambda r: pct_rate(r["Sav_Curr"], r["Sav_Prev"]), axis=1),
                "Loan OS Prev": df["LoanOS_Prev"],
                "Loan OS Curr": df["LoanOS_Curr"],
                "Loan Change": df["LoanOS_Curr"] - df["LoanOS_Prev"],
                "Loan Rate (%)": df.apply(lambda r: pct_rate(r["LoanOS_Curr"], r["LoanOS_Prev"]), axis=1),
            })

            styled_t1 = (
                t1.style
                .format({
                    "Mem Prev": "{:,.0f}", "Mem Curr": "{:,.0f}", "Mem Change": "{:+,.0f}", "Mem Rate (%)": "{:+.2f}%",
                    "Sav Prev": "{:,.0f}", "Sav Curr": "{:,.0f}", "Sav Change": "{:+,.0f}", "Sav Rate (%)": "{:+.2f}%",
                    "Loan OS Prev": "{:,.0f}", "Loan OS Curr": "{:,.0f}", "Loan Change": "{:+,.0f}", "Loan Rate (%)": "{:+.2f}%",
                })
                .map(lambda v: style_change(v, reverse=False), subset=["Mem Change", "Mem Rate (%)", "Sav Change", "Sav Rate (%)", "Loan Change", "Loan Rate (%)"])
            )
            st.dataframe(styled_t1, use_container_width=True, hide_index=True)

            # Table 2: Borrowers, Due & Quality
            st.subheader("2. ঋণগ্রহীতা, মোট বকেয়া ও পোর্টফোলিও মান (OTR / PAR)")
            t2 = pd.DataFrame({
                entity_label: df[entity_label],
                "Bor Prev": df["BorNo_Prev"],
                "Bor Curr": df["BorNo_Curr"],
                "Bor Change": df["BorNo_Curr"] - df["BorNo_Prev"],
                "Bor Rate (%)": df.apply(lambda r: pct_rate(r["BorNo_Curr"], r["BorNo_Prev"]), axis=1),
                "Due Prev": df["DueTot_Amt_Prev"],
                "Due Curr": df["DueTot_Amt_Curr"],
                "Due Change": df["DueTot_Amt_Curr"] - df["DueTot_Amt_Prev"],
                "Due Rate (%)": df.apply(lambda r: pct_rate(r["DueTot_Amt_Curr"], r["DueTot_Amt_Prev"]), axis=1),
                "OTR Curr (%)": df["OTR_Curr"],
                "PAR Curr (%)": df["PAR_Curr"],
            })

            styled_t2 = (
                t2.style
                .format({
                    "Bor Prev": "{:,.0f}", "Bor Curr": "{:,.0f}", "Bor Change": "{:+,.0f}", "Bor Rate (%)": "{:+.2f}%",
                    "Due Prev": "{:,.0f}", "Due Curr": "{:,.0f}", "Due Change": "{:+,.0f}", "Due Rate (%)": "{:+.2f}%",
                    "OTR Curr (%)": "{:.2f}%", "PAR Curr (%)": "{:.2f}%",
                })
                .map(lambda v: style_change(v, reverse=False), subset=["Bor Change", "Bor Rate (%)"])
                .map(lambda v: style_change(v, reverse=True), subset=["Due Change", "Due Rate (%)"])
            )
            st.dataframe(styled_t2, use_container_width=True, hide_index=True)

            # Download processed Excel
            excel_bytes = build_excel_download(df, entity_label)
            st.download_button(
                label="📥 ড্যাশবোর্ড Excel ফাইল হিসেবে ডাউনলোড করুন",
                data=excel_bytes,
                file_name="Universal_Monthly_Progress_Dashboard.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
else:
    st.info("👈 শুরু করতে বাম পাশের সাইডবার থেকে আপনার **Branch** অথবা **Field Officer/Staff** রিপোর্টের **Excel** বা **PDF** ফাইল আপলোড করুন।")
