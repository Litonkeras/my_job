import io
import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

st.set_page_config(
    page_title="Monthly Progress Dashboard",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.title("📊 Monthly Progress & Achievement Dashboard")
st.caption("সদস্য, সঞ্চয়, ঋণস্থিতি, ঋণগ্রহীতা, বকেয়া, OTR ও PAR — যেকোনো Excel বা PDF ফাইল আপলোড করে আগের মাসের সাথে বর্তমান মাসের তুলনা ও অর্জনের হার (%) দেখুন।")

with st.sidebar:
    st.header("📂 Data Input")
    uploaded_file = st.file_uploader(
        "Excel অথবা PDF ফাইল আপলোড করুন (.xlsx / .xls / .pdf)",
        type=["xlsx", "xls", "pdf"]
    )
    st.markdown("---")
    st.markdown(
        "**অন্তর্ভুক্ত মূল সূচকসমূহ:**\n"
        "- সদস্য (Member Balance)\n"
        "- সঞ্চয় (Savings Balance)\n"
        "- ঋণস্থিতি (Loan Outstanding)\n"
        "- ঋণগ্রহীতা (Borrower No)\n"
        "- বকেয়া (Total Due)\n"
        "- OTR ও PAR (%)\n\n"
        "যেকোনো শাখাভিত্তিক (Branch) বা স্টাফভিত্তিক (Field Officer) রিপোর্ট আপলোড করলেই স্বয়ংক্রিয়ভাবে সবার তথ্য চলে আসবে।"
    )


def clean_num(val):
    if val is None:
        return None
    s = str(val).replace("\n", " ").replace(",", "").replace("%", "").strip()
    if s in ("", "-", "—", "None", "nan", "NaN"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def is_number(val):
    return clean_num(val) is not None


def extract_rows_from_pdf(pdf_file):
    """Simple, clean PDF table extraction using pdfplumber."""
    all_rows = []
    max_cols = 0
    pdf_file.seek(0)
    with pdfplumber.open(pdf_file) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            for table in tables:
                for row in table:
                    if row and any(c is not None and str(c).strip() != "" for c in row):
                        all_rows.append([str(c).replace("\n", " ").strip() if c is not None else "" for c in row])
                        if len(row) > max_cols:
                            max_cols = len(row)
    if not all_rows:
        return None
    normalized = [r + [""] * (max_cols - len(r)) for r in all_rows]
    return pd.DataFrame(normalized)


def detect_layout_and_parse(raw_df):
    ncols = raw_df.shape[1]

    # Detect entity name label
    header_text = " ".join(str(v) for v in raw_df.iloc[:min(6, len(raw_df)), 0].tolist()).lower()
    if "officer" in header_text or "staff" in header_text:
        entity_label = "Field Officer Name"
    elif "branch" in header_text:
        entity_label = "Branch"
    else:
        entity_label = "Branch / Staff"

    # Find first data row (col 0 has a name, followed by numbers)
    start_row = None
    for idx in range(len(raw_df)):
        val0 = str(raw_df.iloc[idx, 0]).strip()
        if val0.lower() not in ("", "branch", "field officer name", "staff name", "nan", "none", "total", "grand total"):
            num_count = sum(1 for c in range(1, min(8, ncols)) if is_number(raw_df.iloc[idx, c]))
            if num_count >= 3:
                start_row = idx
                break

    if start_row is None:
        return None, entity_label

    # Map the 7 core metrics: Member, Savings, Loan OS, Borrower, Due, OTR, PAR
    # Supports both 39-col Branch report & 27-col Field Officer report
    if ncols >= 35:
        col_map = {
            "Mem_Prev": 1, "Mem_Curr": 2,
            "Sav_Prev": 7, "Sav_Curr": 8,
            "LoanOS_Prev": 10, "LoanOS_Curr": 11,
            "BorNo_Prev": 16, "BorNo_Curr": 17,
            "DueTot_Prev": 24, "DueTot_Curr": 30,
            "OTR_Curr": 37, "PAR_Curr": 38,
        }
    elif ncols >= 25:
        col_map = {
            "Mem_Prev": 1, "Mem_Curr": 2,
            "Sav_Prev": 5, "Sav_Curr": 6,
            "LoanOS_Prev": 7, "LoanOS_Curr": 8,
            "BorNo_Prev": 11, "BorNo_Curr": 12,
            "DueTot_Prev": 18, "DueTot_Curr": 24,
            "OTR_Curr": 25, "PAR_Curr": 26,
        }
    else:
        # Generic fallback: always grab OTR/PAR from last 2 columns
        col_map = {
            "Mem_Prev": min(1, ncols - 1), "Mem_Curr": min(2, ncols - 1),
            "Sav_Prev": min(5, ncols - 1), "Sav_Curr": min(6, ncols - 1),
            "LoanOS_Prev": min(7, ncols - 1), "LoanOS_Curr": min(8, ncols - 1),
            "BorNo_Prev": min(11, ncols - 1), "BorNo_Curr": min(12, ncols - 1),
            "DueTot_Prev": max(0, ncols - 4), "DueTot_Curr": max(0, ncols - 3),
            "OTR_Curr": max(0, ncols - 2), "PAR_Curr": max(0, ncols - 1),
        }

    rows = []
    for i in range(start_row, len(raw_df)):
        row = raw_df.iloc[i]
        name_str = str(row[0]).strip()

        # Stop at blank TOTAL row (where col 0 is empty but numbers exist)
        if name_str == "" or name_str.lower() in ("nan", "none"):
            if sum(1 for c in range(1, min(8, ncols)) if is_number(row[c])) >= 4:
                break
            continue

        if name_str.upper() in ("TOTAL", "GRAND TOTAL", "SUB TOTAL", "SUBTOTAL"):
            break

        # Skip footnote rows like "*1", "*2"
        if sum(1 for c in range(1, min(8, ncols)) if is_number(row[c])) < 3:
            continue

        def val(key):
            idx = col_map[key]
            if idx < 0 or idx >= len(row):
                return 0.0
            v = clean_num(row[idx])
            return 0.0 if v is None else v

        rows.append({
            entity_label: name_str,
            "Mem_Prev": val("Mem_Prev"),
            "Mem_Curr": val("Mem_Curr"),
            "Sav_Prev": val("Sav_Prev"),
            "Sav_Curr": val("Sav_Curr"),
            "LoanOS_Prev": val("LoanOS_Prev"),
            "LoanOS_Curr": val("LoanOS_Curr"),
            "BorNo_Prev": val("BorNo_Prev"),
            "BorNo_Curr": val("BorNo_Curr"),
            "DueTot_Prev": val("DueTot_Prev"),
            "DueTot_Curr": val("DueTot_Curr"),
            "OTR_Curr": val("OTR_Curr"),
            "PAR_Curr": val("PAR_Curr"),
        })

    return pd.DataFrame(rows), entity_label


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
            row["DueTot_Prev"], row["DueTot_Curr"], f"=S{excel_r}-R{excel_r}", f"=IFERROR((S{excel_r}-R{excel_r})/R{excel_r},0)",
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

    last_r = len(df) + 1
    green_fill = PatternFill(start_color="E6F4EA", fill_type="solid")
    red_fill = PatternFill(start_color="FCE8E6", fill_type="solid")
    green_rule = CellIsRule(operator="greaterThan", formula=["0"], fill=green_fill, font=Font(color="137333", bold=True))
    red_rule = CellIsRule(operator="lessThan", formula=["0"], fill=red_fill, font=Font(color="C5221F", bold=True))

    for rng in [f"D2:E{last_r}", f"H2:I{last_r}", f"L2:M{last_r}", f"P2:Q{last_r}"]:
        ws.conditional_formatting.add(rng, green_rule)
        ws.conditional_formatting.add(rng, red_rule)

    ws.conditional_formatting.add(
        f"T2:U{last_r}",
        CellIsRule(operator="greaterThan", formula=["0"], fill=red_fill, font=Font(color="C5221F", bold=True))
    )
    ws.conditional_formatting.add(
        f"T2:U{last_r}",
        CellIsRule(operator="lessThan", formula=["0"], fill=green_fill, font=Font(color="137333", bold=True))
    )

    for col_idx in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 24 if col_idx == 1 else 14

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


if uploaded_file is not None:
    if uploaded_file.name.lower().endswith(".pdf"):
        raw_df = extract_rows_from_pdf(uploaded_file)
    else:
        xls = pd.ExcelFile(uploaded_file)
        sheet_choice = st.sidebar.selectbox("শিট নির্বাচন করুন (Select Sheet)", xls.sheet_names)
        raw_df = pd.read_excel(uploaded_file, sheet_name=sheet_choice, header=None)

    if raw_df is None or raw_df.empty:
        st.error("এই ফাইলে কোনো টেবিল ডেটা পাওয়া যায়নি। অনুগ্রহ করে সঠিক Excel বা PDF ফাইল আপলোড করুন।")
    else:
        df, entity_label = detect_layout_and_parse(raw_df)

        if df is None or df.empty:
            st.error("প্রত্যাশিত কলাম ফরম্যাটে ডেটা পাওয়া যায়নি। অনুগ্রহ করে সঠিক ফাইল আপলোড করুন।")
        else:
            st.success(f"✅ সফলভাবে মোট **{len(df)}** জন/শাখার তথ্য লোড হয়েছে।")

            # KPI Cards
            tot_mem_prev, tot_mem_curr = df["Mem_Prev"].sum(), df["Mem_Curr"].sum()
            tot_sav_prev, tot_sav_curr = df["Sav_Prev"].sum(), df["Sav_Curr"].sum()
            tot_loan_prev, tot_loan_curr = df["LoanOS_Prev"].sum(), df["LoanOS_Curr"].sum()
            tot_bor_prev, tot_bor_curr = df["BorNo_Prev"].sum(), df["BorNo_Curr"].sum()
            tot_due_prev, tot_due_curr = df["DueTot_Prev"].sum(), df["DueTot_Curr"].sum()
            avg_otr = df["OTR_Curr"].mean()
            avg_par = df["PAR_Curr"].mean()

            c1, c2, c3, c4, c5, c6 = st.columns(6)
            c1.metric("মোট সদস্য", f"{tot_mem_curr:,.0f}", f"{pct_rate(tot_mem_curr, tot_mem_prev):+.2f}%")
            c2.metric("সঞ্চয় স্থিতি", f"{tot_sav_curr:,.0f}", f"{pct_rate(tot_sav_curr, tot_sav_prev):+.2f}%")
            c3.metric("ঋণস্থিতি", f"{tot_loan_curr:,.0f}", f"{pct_rate(tot_loan_curr, tot_loan_prev):+.2f}%")
            c4.metric("সক্রিয় ঋণগ্রহীতা", f"{tot_bor_curr:,.0f}", f"{pct_rate(tot_bor_curr, tot_bor_prev):+.2f}%")
            c5.metric("মোট বকেয়া", f"{tot_due_curr:,.0f}", f"{pct_rate(tot_due_curr, tot_due_prev):+.2f}%", delta_color="inverse")
            c6.metric("গড় OTR / PAR", f"{avg_otr:.2f}%", f"PAR: {avg_par:.2f}%", delta_color="off")

            st.markdown("---")

            # Table 1: Member, Savings, Loan OS
            st.subheader(f"1. {entity_label} ভিত্তিক মূল অগ্রগতি (সদস্য, সঞ্চয় ও ঋণস্থিতি)")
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

            # Table 2: Borrower, Due, OTR, PAR
            st.subheader("2. ঋণগ্রহীতা, মোট বকেয়া ও পোর্টফোলিও মান (OTR / PAR)")
            t2 = pd.DataFrame({
                entity_label: df[entity_label],
                "Bor Prev": df["BorNo_Prev"],
                "Bor Curr": df["BorNo_Curr"],
                "Bor Change": df["BorNo_Curr"] - df["BorNo_Prev"],
                "Bor Rate (%)": df.apply(lambda r: pct_rate(r["BorNo_Curr"], r["BorNo_Prev"]), axis=1),
                "Due Prev": df["DueTot_Prev"],
                "Due Curr": df["DueTot_Curr"],
                "Due Change": df["DueTot_Curr"] - df["DueTot_Prev"],
                "Due Rate (%)": df.apply(lambda r: pct_rate(r["DueTot_Curr"], r["DueTot_Prev"]), axis=1),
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
                file_name="Monthly_Progress_Dashboard.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
else:
    st.info("👈 শুরু করতে বাম পাশের সাইডবার থেকে আপনার **Excel** বা **PDF** ফাইলটি আপলোড করুন।")
