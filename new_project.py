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
st.caption("সদস্য, সঞ্চয়, ঋণস্থিতি, ঋণগ্রহীতা, বকেয়া, OTR ও PAR — যেকোনো Excel বা PDF ফাইল আপলোড করে আগের মাসের সাথে বর্তমান মাসের তুলনা, মোট যোগফল, গড় ও অর্জনের হার (%) দেখুন।")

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
        "- OTR ও PAR (% + অর্জনের হার)\n\n"
        "প্রতিটি টেবিলের নিচে **মোট যোগফল (TOTAL)** এবং **শতকরার গড় (AVG %)** যুক্ত করা হয়েছে।"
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

        if name_str == "" or name_str.lower() in ("nan", "none"):
            if sum(1 for c in range(1, min(8, ncols)) if is_number(row[c])) >= 4:
                break
            continue

        if name_str.upper() in ("TOTAL", "GRAND TOTAL", "SUB TOTAL", "SUBTOTAL"):
            break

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


def build_summary_table1(df, entity_label):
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

    tot_mem_p, tot_mem_c = df["Mem_Prev"].sum(), df["Mem_Curr"].sum()
    tot_sav_p, tot_sav_c = df["Sav_Prev"].sum(), df["Sav_Curr"].sum()
    tot_ln_p, tot_ln_c = df["LoanOS_Prev"].sum(), df["LoanOS_Curr"].sum()

    total_row = {
        entity_label: "TOTAL (মোট যোগফল)",
        "Mem Prev": tot_mem_p,
        "Mem Curr": tot_mem_c,
        "Mem Change": tot_mem_c - tot_mem_p,
        "Mem Rate (%)": pct_rate(tot_mem_c, tot_mem_p),
        "Sav Prev": tot_sav_p,
        "Sav Curr": tot_sav_c,
        "Sav Change": tot_sav_c - tot_sav_p,
        "Sav Rate (%)": pct_rate(tot_sav_c, tot_sav_p),
        "Loan OS Prev": tot_ln_p,
        "Loan OS Curr": tot_ln_c,
        "Loan Change": tot_ln_c - tot_ln_p,
        "Loan Rate (%)": pct_rate(tot_ln_c, tot_ln_p),
    }

    avg_row = {
        entity_label: "AVG % (শতকরার গড়)",
        "Mem Prev": df["Mem_Prev"].mean(),
        "Mem Curr": df["Mem_Curr"].mean(),
        "Mem Change": (df["Mem_Curr"] - df["Mem_Prev"]).mean(),
        "Mem Rate (%)": t1["Mem Rate (%)"].mean(),
        "Sav Prev": df["Sav_Prev"].mean(),
        "Sav Curr": df["Sav_Curr"].mean(),
        "Sav Change": (df["Sav_Curr"] - df["Sav_Prev"]).mean(),
        "Sav Rate (%)": t1["Sav Rate (%)"].mean(),
        "Loan OS Prev": df["LoanOS_Prev"].mean(),
        "Loan OS Curr": df["LoanOS_Curr"].mean(),
        "Loan Change": (df["LoanOS_Curr"] - df["LoanOS_Prev"]).mean(),
        "Loan Rate (%)": t1["Loan Rate (%)"].mean(),
    }

    return pd.concat([t1, pd.DataFrame([total_row, avg_row])], ignore_index=True)


def build_summary_table2(df, entity_label, otr_target=95.0, par_target=5.0):
    otr_ach = df["OTR_Curr"].apply(lambda x: (x / otr_target) * 100.0 if otr_target else 0.0)
    # For PAR, lower is better: achievement relative to target threshold
    par_ach = df["PAR_Curr"].apply(lambda x: (par_target / x) * 100.0 if x > 0 else 100.0)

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
        "OTR Ach (%)": otr_ach,
        "PAR Curr (%)": df["PAR_Curr"],
        "PAR Ach (%)": par_ach,
    })

    tot_bor_p, tot_bor_c = df["BorNo_Prev"].sum(), df["BorNo_Curr"].sum()
    tot_due_p, tot_due_c = df["DueTot_Prev"].sum(), df["DueTot_Curr"].sum()
    avg_otr = df["OTR_Curr"].mean()
    avg_par = df["PAR_Curr"].mean()

    total_row = {
        entity_label: "TOTAL (মোট যোগফল)",
        "Bor Prev": tot_bor_p,
        "Bor Curr": tot_bor_c,
        "Bor Change": tot_bor_c - tot_bor_p,
        "Bor Rate (%)": pct_rate(tot_bor_c, tot_bor_p),
        "Due Prev": tot_due_p,
        "Due Curr": tot_due_c,
        "Due Change": tot_due_c - tot_due_p,
        "Due Rate (%)": pct_rate(tot_due_c, tot_due_p),
        "OTR Curr (%)": avg_otr,
        "OTR Ach (%)": (avg_otr / otr_target) * 100.0 if otr_target else 0.0,
        "PAR Curr (%)": avg_par,
        "PAR Ach (%)": (par_target / avg_par) * 100.0 if avg_par > 0 else 100.0,
    }

    avg_row = {
        entity_label: "AVG % (শতকরার গড়)",
        "Bor Prev": df["BorNo_Prev"].mean(),
        "Bor Curr": df["BorNo_Curr"].mean(),
        "Bor Change": (df["BorNo_Curr"] - df["BorNo_Prev"]).mean(),
        "Bor Rate (%)": t2["Bor Rate (%)"].mean(),
        "Due Prev": df["DueTot_Prev"].mean(),
        "Due Curr": df["DueTot_Curr"].mean(),
        "Due Change": (df["DueTot_Curr"] - df["DueTot_Prev"]).mean(),
        "Due Rate (%)": t2["Due Rate (%)"].mean(),
        "OTR Curr (%)": avg_otr,
        "OTR Ach (%)": t2["OTR Ach (%)"].mean(),
        "PAR Curr (%)": avg_par,
        "PAR Ach (%)": t2["PAR Ach (%)"].mean(),
    }

    return pd.concat([t2, pd.DataFrame([total_row, avg_row])], ignore_index=True)


def style_table1(t1, entity_label):
    n_data = len(t1) - 2

    def fmt_row(row):
        styles = [""] * len(row)
        idx = row.name
        if idx == n_data:
            return ["background-color: #E8EEF5; color: #1B365D; font-weight: bold;"] * len(row)
        if idx == n_data + 1:
            return ["background-color: #F4F6F9; color: #2E6B62; font-weight: bold;"] * len(row)

        rate_cols = ["Mem Change", "Mem Rate (%)", "Sav Change", "Sav Rate (%)", "Loan Change", "Loan Rate (%)"]
        for col in rate_cols:
            c_idx = t1.columns.get_loc(col)
            val = row[col]
            if pd.notna(val) and val > 0:
                styles[c_idx] = "background-color: #E6F4EA; color: #137333; font-weight: bold;"
            elif pd.notna(val) and val < 0:
                styles[c_idx] = "background-color: #FCE8E6; color: #C5221F; font-weight: bold;"
        return styles

    return (
        t1.style
        .format({
            "Mem Prev": "{:,.0f}", "Mem Curr": "{:,.0f}", "Mem Change": "{:+,.0f}", "Mem Rate (%)": "{:+.2f}%",
            "Sav Prev": "{:,.0f}", "Sav Curr": "{:,.0f}", "Sav Change": "{:+,.0f}", "Sav Rate (%)": "{:+.2f}%",
            "Loan OS Prev": "{:,.0f}", "Loan OS Curr": "{:,.0f}", "Loan Change": "{:+,.0f}", "Loan Rate (%)": "{:+.2f}%",
        })
        .apply(fmt_row, axis=1)
    )


def style_table2(t2, entity_label, otr_target=95.0, par_target=5.0):
    n_data = len(t2) - 2

    def fmt_row(row):
        styles = [""] * len(row)
        idx = row.name
        if idx == n_data:
            return ["background-color: #E8EEF5; color: #1B365D; font-weight: bold;"] * len(row)
        if idx == n_data + 1:
            return ["background-color: #F4F6F9; color: #2E6B62; font-weight: bold;"] * len(row)

        for col in ["Bor Change", "Bor Rate (%)"]:
            c_idx = t2.columns.get_loc(col)
            val = row[col]
            if pd.notna(val) and val > 0:
                styles[c_idx] = "background-color: #E6F4EA; color: #137333; font-weight: bold;"
            elif pd.notna(val) and val < 0:
                styles[c_idx] = "background-color: #FCE8E6; color: #C5221F; font-weight: bold;"

        for col in ["Due Change", "Due Rate (%)"]:
            c_idx = t2.columns.get_loc(col)
            val = row[col]
            if pd.notna(val) and val < 0:
                styles[c_idx] = "background-color: #E6F4EA; color: #137333; font-weight: bold;"
            elif pd.notna(val) and val > 0:
                styles[c_idx] = "background-color: #FCE8E6; color: #C5221F; font-weight: bold;"

        otr_idx = t2.columns.get_loc("OTR Ach (%)")
        if row["OTR Curr (%)"] >= otr_target:
            styles[otr_idx] = "background-color: #E6F4EA; color: #137333; font-weight: bold;"
        else:
            styles[otr_idx] = "background-color: #FCE8E6; color: #C5221F; font-weight: bold;"

        par_idx = t2.columns.get_loc("PAR Ach (%)")
        if row["PAR Curr (%)"] <= par_target:
            styles[par_idx] = "background-color: #E6F4EA; color: #137333; font-weight: bold;"
        else:
            styles[par_idx] = "background-color: #FCE8E6; color: #C5221F; font-weight: bold;"

        return styles

    return (
        t2.style
        .format({
            "Bor Prev": "{:,.0f}", "Bor Curr": "{:,.0f}", "Bor Change": "{:+,.0f}", "Bor Rate (%)": "{:+.2f}%",
            "Due Prev": "{:,.0f}", "Due Curr": "{:,.0f}", "Due Change": "{:+,.0f}", "Due Rate (%)": "{:+.2f}%",
            "OTR Curr (%)": "{:.2f}%", "OTR Ach (%)": "{:.2f}%",
            "PAR Curr (%)": "{:.2f}%", "PAR Ach (%)": "{:.2f}%",
        })
        .apply(fmt_row, axis=1)
    )


def build_excel_download(df, entity_label, otr_target=95.0, par_target=5.0):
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
        "OTR Curr (%)", "OTR Ach (%)", "PAR Curr (%)", "PAR Ach (%)"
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
            row["OTR_Curr"] / 100.0, f"=IFERROR(V{excel_r}/{otr_target/100.0},0)",
            row["PAR_Curr"] / 100.0, f"=IFERROR({par_target/100.0}/X{excel_r},0)"
        ]
        ws.append(vals)
        for col_idx in range(1, len(vals) + 1):
            c = ws.cell(row=excel_r, column=col_idx)
            c.border = border_all
            if col_idx in (5, 9, 13, 17, 21):
                c.number_format = "+0.00%;-0.00%;0.00%"
            elif col_idx in (22, 23, 24, 25):
                c.number_format = "0.00%"
            elif col_idx > 1:
                c.number_format = "#,##0"

    last_r = len(df) + 1
    tot_r = last_r + 1
    avg_r = last_r + 2

    # TOTAL Row
    ws.cell(row=tot_r, column=1, value="TOTAL")
    for col_idx in range(2, len(headers) + 1):
        col_let = get_column_letter(col_idx)
        cell = ws.cell(row=tot_r, column=col_idx)
        if col_idx in (22, 23, 24, 25):
            cell.value = f"=AVERAGE({col_let}2:{col_let}{last_r})"
            cell.number_format = "0.00%"
        elif col_idx in (5, 9, 13, 17, 21):
            prev_let = get_column_letter(col_idx - 3)
            curr_let = get_column_letter(col_idx - 4)
            cell.value = f"=IFERROR(({curr_let}{tot_r}-{prev_let}{tot_r})/{prev_let}{tot_r},0)"
            cell.number_format = "+0.00%;-0.00%;0.00%"
        else:
            cell.value = f"=SUM({col_let}2:{col_let}{last_r})"
            cell.number_format = "#,##0"
        cell.font = Font(bold=True, color=navy)
        cell.fill = PatternFill(start_color="E8EEF5", fill_type="solid")
        cell.border = border_all

    # AVG % Row
    ws.cell(row=avg_r, column=1, value="AVG %")
    for col_idx in range(2, len(headers) + 1):
        col_let = get_column_letter(col_idx)
        cell = ws.cell(row=avg_r, column=col_idx)
        cell.value = f"=AVERAGE({col_let}2:{col_let}{last_r})"
        if col_idx in (5, 9, 13, 17, 21):
            cell.number_format = "+0.00%;-0.00%;0.00%"
        elif col_idx in (22, 23, 24, 25):
            cell.number_format = "0.00%"
        else:
            cell.number_format = "#,##0.0"
        cell.font = Font(bold=True, color=teal)
        cell.fill = PatternFill(start_color="F4F6F9", fill_type="solid")
        cell.border = border_all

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

            # Target inputs for OTR & PAR Achievement Rate
            tc1, tc2, _ = st.columns([1, 1, 4])
            with tc1:
                otr_target = st.number_input("OTR Target (%)", min_value=1.0, max_value=100.0, value=95.0, step=0.5)
            with tc2:
                par_target = st.number_input("PAR Target Max (%)", min_value=0.1, max_value=100.0, value=5.0, step=0.5)

            # KPI Cards
            tot_mem_prev, tot_mem_curr = df["Mem_Prev"].sum(), df["Mem_Curr"].sum()
            tot_sav_prev, tot_sav_curr = df["Sav_Prev"].sum(), df["Sav_Curr"].sum()
            tot_loan_prev, tot_loan_curr = df["LoanOS_Prev"].sum(), df["LoanOS_Curr"].sum()
            tot_bor_prev, tot_bor_curr = df["BorNo_Prev"].sum(), df["BorNo_Curr"].sum()
            tot_due_prev, tot_due_curr = df["DueTot_Prev"].sum(), df["DueTot_Curr"].sum()
            avg_otr = df["OTR_Curr"].mean()
            avg_par = df["PAR_Curr"].mean()
            avg_otr_ach = (avg_otr / otr_target) * 100.0 if otr_target else 0.0
            avg_par_ach = (par_target / avg_par) * 100.0 if avg_par > 0 else 100.0

            c1, c2, c3, c4, c5, c6 = st.columns(6)
            c1.metric("মোট সদস্য", f"{tot_mem_curr:,.0f}", f"{pct_rate(tot_mem_curr, tot_mem_prev):+.2f}%")
            c2.metric("সঞ্চয় স্থিতি", f"{tot_sav_curr:,.0f}", f"{pct_rate(tot_sav_curr, tot_sav_prev):+.2f}%")
            c3.metric("ঋণস্থিতি", f"{tot_loan_curr:,.0f}", f"{pct_rate(tot_loan_curr, tot_loan_prev):+.2f}%")
            c4.metric("সক্রিয় ঋণগ্রহীতা", f"{tot_bor_curr:,.0f}", f"{pct_rate(tot_bor_curr, tot_bor_prev):+.2f}%")
            c5.metric("মোট বকেয়া", f"{tot_due_curr:,.0f}", f"{pct_rate(tot_due_curr, tot_due_prev):+.2f}%", delta_color="inverse")
            c6.metric("গড় OTR / PAR", f"{avg_otr:.2f}% / {avg_par:.2f}%", f"Ach: OTR {avg_otr_ach:.1f}% | PAR {avg_par_ach:.1f}%", delta_color="off")

            st.markdown("---")

            # Table 1: Member, Savings, Loan OS
            st.subheader(f"1. {entity_label} ভিত্তিক মূল অগ্রগতি (সদস্য, সঞ্চয় ও ঋণস্থিতি)")
            t1 = build_summary_table1(df, entity_label)
            st.dataframe(style_table1(t1, entity_label), use_container_width=True, hide_index=True)

            # Table 2: Borrower, Due, OTR, PAR + Achievement Rate
            st.subheader("2. ঋণগ্রহীতা, মোট বকেয়া ও পোর্টফোলিও মান (OTR / PAR ও অর্জনের হার)")
            t2 = build_summary_table2(df, entity_label, otr_target=otr_target, par_target=par_target)
            st.dataframe(style_table2(t2, entity_label, otr_target=otr_target, par_target=par_target), use_container_width=True, hide_index=True)

            # Download processed Excel
            excel_bytes = build_excel_download(df, entity_label, otr_target=otr_target, par_target=par_target)
            st.download_button(
                label="📥 ড্যাশবোর্ড Excel ফাইল হিসেবে ডাউনলোড করুন",
                data=excel_bytes,
                file_name="Monthly_Progress_Dashboard.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
else:
    st.info("👈 শুরু করতে বাম পাশের সাইডবার থেকে আপনার **Excel** বা **PDF** ফাইলটি আপলোড করুন।")
