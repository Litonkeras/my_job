import io
import os
import sqlite3
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Khulshi Region Portal",
    page_icon="📊",
    layout="wide",
)

DATA_DIR = "saved_data"
DB_PATH = os.path.join(DATA_DIR, "khulshi_unified.db")
os.makedirs(DATA_DIR, exist_ok=True)

FILE_OPTIONS = {
    "report_dashboard": "1. খুলশী রিজিওনাল পারফরম্যান্স ড্যাশবোর্ড",
    "budget_dashboard": "2. খুলশী বাজেট ড্যাশবোর্ড",
    "otr_par_crr": "3. প্রোডাক্ট-ভিত্তিক OTR, PAR ও CRR ড্যাশবোর্ড",
}

BUDGET_MONTH_MAP = {
    "Col_2": "জুন ’২৬ (প্রকৃত)",
    "Col_3": "জুলাই ’২৬",
    "Col_4": "আগস্ট ’২৬",
    "Col_5": "সেপ্টেম্বর ’২৬",
    "Col_6": "অক্টোবর ’২৬",
    "Col_7": "নভেম্বর ’২৬",
    "Col_8": "ডিসেম্বর ’২৬",
    "Col_9": "জানুয়ারি ’২৭",
    "Col_10": "ফেব্রুয়ারি ’২৭",
    "Col_11": "মার্চ ’২৭",
    "Col_12": "এপ্রিল ’২৭",
    "Col_13": "মে ’২৭",
    "Col_14": "জুন ’২৭",
    "Col_15": "মোট (বার্ষিক)",
}
REVERSE_MONTH_MAP = {v: k for k, v in BUDGET_MONTH_MAP.items()}
HIDDEN_BUDGET_COLS = {"ID", "ক্রমিক", "Lookup_Key"}

MONTHS_12 = [
    "July", "August", "September", "October", "November", "December",
    "January", "February", "March", "April", "May", "June",
]

REPORT_SUM_COLS = [
    "Samity", "Member", "Borrower", "Disbursment", "Loan Collection",
    "Outstanding", "Savings Collection", "Savings Refund", "Savings Balance",
    "Due", "Total Due", "STD", "Total Income", "Total Expense", "Profit",
]

EXCLUDE_COMPARE_COLS = {
    "month", "branch name", "otr", "par", "date", "sl", "id", "ক্রমিক", "_rank",
}

DEFAULT_BRANCHES = [
    "Baijid Bostami",
    "Bondoetila",
    "Shantirhat",
    "Khulshi",
    "Madarbari",
    "Chandgaon",
]


def build_month_sequence_25_to_29():
    month_abbrs = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    seq = []
    for year in range(25, 30):
        for m in month_abbrs:
            seq.append(f"{year}-{m}")
    return seq


MONTH_SEQUENCE = build_month_sequence_25_to_29()
MONTH_RANK = {m: i for i, m in enumerate(MONTH_SEQUENCE)}

# ---------------- Styling ----------------
st.markdown(
    """
<style>
.portal-bar {
    background: #f8fafc;
    border: 1px solid #e2e8f0;
    border-radius: 12px;
    padding: 14px 20px;
    margin-bottom: 14px;
}
.portal-title {
    font-size: 22px;
    font-weight: 800;
    color: #0b2568;
    margin: 0;
    line-height: 1.2;
}
.portal-sub {
    font-size: 13px;
    color: #475569;
    margin: 2px 0 0 0;
}
.navy-banner {
    background: linear-gradient(90deg, #0b2568 0%, #163a8a 100%);
    color: #ffffff;
    padding: 20px 26px;
    border-radius: 12px;
    margin-bottom: 14px;
}
.navy-banner h2 {
    margin: 0;
    font-size: 28px;
    font-weight: 700;
    color: #ffffff;
}
.navy-banner p {
    margin: 6px 0 0 0;
    font-size: 14px;
    color: #dce6ff;
}
.kpi-card {
    background: #ffffff;
    border: 1px solid #e5e7eb;
    border-radius: 10px;
    padding: 14px 16px;
    box-shadow: 0 2px 6px rgba(0,0,0,0.04);
    margin-bottom: 12px;
}
.kpi-title {
    font-size: 12px;
    font-weight: 700;
    color: #3b5998;
    text-transform: uppercase;
}
.kpi-val {
    font-size: 26px;
    font-weight: 800;
    color: #111827;
    margin: 4px 0;
}
.kpi-sub {
    font-size: 12px;
    color: #6b7280;
}
.border-blue { border-left: 5px solid #2563eb; }
.border-teal { border-left: 5px solid #0d9488; }
.border-green { border-left: 5px solid #16a34a; }
.border-amber { border-left: 5px solid #d97706; }
.border-red { border-left: 5px solid #dc2626; }
.border-indigo { border-left: 5px solid #4f46e5; }
[data-testid="stDataEditor"] {
    overflow-x: auto;
}
</style>
""",
    unsafe_allow_html=True,
)


# ---------------- Decimal & Column Width Helpers ----------------
def norm_col(name: str) -> str:
    return " ".join(str(name).strip().lower().split())


def round_df_2(df: pd.DataFrame, exclude_cols=None) -> pd.DataFrame:
    if df.empty:
        return df.copy()
    exclude = set(exclude_cols or [])
    out = df.copy()
    for col in out.columns:
        if col in exclude:
            continue
        if pd.api.types.is_numeric_dtype(out[col]):
            out[col] = pd.to_numeric(out[col], errors="coerce").round(2)
    return out


def color_variance(val):
    try:
        num = float(val)
        if num > 0:
            return "background-color: #dcfce7; color: #166534; font-weight: 600;"
        if num < 0:
            return "background-color: #fee2e2; color: #991b1b; font-weight: 600;"
    except Exception:
        pass
    return ""


def format_2dec_style(df: pd.DataFrame, exclude_cols=None, variance_cols=None):
    exclude = set(exclude_cols or [])
    num_cols = [
        c for c in df.columns
        if c not in exclude and pd.api.types.is_numeric_dtype(df[c])
    ]
    fmt_map = {c: "{:.2f}" for c in num_cols}
    styler = df.style.format(fmt_map, na_rep="")
    if variance_cols:
        valid_var = [c for c in variance_cols if c in df.columns]
        if valid_var:
            styler = styler.map(color_variance, subset=valid_var)
    return styler


def build_dynamic_column_config(df: pd.DataFrame, text_cols=None, min_width=90, max_width=320):
    text_set = set(text_cols or [])
    col_cfg = {}

    for col in df.columns:
        col_str = str(col)
        header_len = len(col_str)
        max_val_len = 0

        if not df.empty:
            series = df[col]
            if pd.api.types.is_numeric_dtype(series) and col_str not in text_set:
                formatted = series.fillna(0).map(lambda v: f"{float(v):,.2f}")
                max_val_len = int(formatted.str.len().max() or 0)
            else:
                formatted = series.fillna("").astype(str)
                max_val_len = int(formatted.str.len().max() or 0)

        effective_len = max(header_len, max_val_len)
        width = max(min_width, min(max_width, int(effective_len * 9.5 + 48)))

        if col_str in text_set or (not df.empty and not pd.api.types.is_numeric_dtype(df[col])):
            col_cfg[col_str] = st.column_config.TextColumn(label=col_str, width=width)
        else:
            col_cfg[col_str] = st.column_config.NumberColumn(
                label=col_str,
                width=width,
                format="%.2f",
            )
    return col_cfg


def kpi_card(title: str, val: str, sub: str, border_cls: str):
    st.markdown(
        f"""
        <div class="kpi-card {border_cls}">
            <div class="kpi-title">{title}</div>
            <div class="kpi-val">{val}</div>
            <div class="kpi-sub">{sub}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ---------------- Database & File Helpers ----------------
def get_conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)


def init_db():
    conn = get_conn()
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS file_registry (
            file_key TEXT PRIMARY KEY,
            file_name TEXT,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    conn.commit()
    conn.close()


def detect_file_key(file_name: str):
    name = file_name.lower()
    if "budget" in name:
        return "budget_dashboard"
    if any(k in name for k in ["otr", "par", "crr", "product"]):
        return "otr_par_crr"
    if any(k in name for k in ["report", "july", "june", "khulshi"]):
        return "report_dashboard"
    return None


def save_excel_to_db(file_key: str, file_name: str, uploaded_file):
    excel_path = os.path.join(DATA_DIR, f"{file_key}.xlsx")
    with open(excel_path, "wb") as f:
        f.write(uploaded_file.getbuffer())

    xls = pd.ExcelFile(excel_path)
    conn = get_conn()
    cur = conn.cursor()

    cur.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name LIKE ?",
        (f"{file_key}__%",),
    )
    for (tbl,) in cur.fetchall():
        cur.execute(f'DROP TABLE IF EXISTS "{tbl}"')

    for sheet in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=sheet)
        df.columns = [str(c) for c in df.columns]
        df.to_sql(f"{file_key}__{sheet}", conn, if_exists="replace", index=False)

    cur.execute(
        """
        INSERT OR REPLACE INTO file_registry (file_key, file_name, updated_at)
        VALUES (?, ?, CURRENT_TIMESTAMP)
        """,
        (file_key, file_name),
    )
    conn.commit()
    conn.close()


def get_registry() -> pd.DataFrame:
    conn = get_conn()
    df = pd.read_sql("SELECT file_key, file_name, updated_at FROM file_registry", conn)
    conn.close()
    return df


def get_sheets(file_key: str):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name LIKE ?",
        (f"{file_key}__%",),
    )
    sheets = [row[0].split("__", 1)[1] for row in cur.fetchall()]
    conn.close()
    return sheets


def load_sheet(file_key: str, sheet_name: str) -> pd.DataFrame:
    conn = get_conn()
    try:
        df = pd.read_sql(f'SELECT * FROM "{file_key}__{sheet_name}"', conn)
    except Exception:
        df = pd.DataFrame()
    conn.close()
    return df


def save_sheet(file_key: str, sheet_name: str, df: pd.DataFrame):
    conn = get_conn()
    df.to_sql(f"{file_key}__{sheet_name}", conn, if_exists="replace", index=False)
    conn.execute(
        "UPDATE file_registry SET updated_at = CURRENT_TIMESTAMP WHERE file_key = ?",
        (file_key,),
    )
    conn.commit()
    conn.close()


def delete_file(file_key: str):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name LIKE ?",
        (f"{file_key}__%",),
    )
    for (tbl,) in cur.fetchall():
        cur.execute(f'DROP TABLE IF EXISTS "{tbl}"')
    cur.execute("DELETE FROM file_registry WHERE file_key = ?", (file_key,))
    conn.commit()
    conn.close()

    excel_path = os.path.join(DATA_DIR, f"{file_key}.xlsx")
    if os.path.exists(excel_path):
        os.remove(excel_path)


def export_excel_bytes(file_key: str) -> bytes:
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for sheet in get_sheets(file_key):
            df = load_sheet(file_key, sheet)
            drop_cols = [c for c in ["ID", "ক্রমিক"] if c in df.columns]
            if drop_cols:
                df = df.drop(columns=drop_cols)
            df = round_df_2(df)
            df.to_excel(writer, sheet_name=sheet[:31], index=False)
    return out.getvalue()


# ---------------- Report Parsing & Sequence Helpers ----------------
def format_month_label(val):
    if pd.isna(val) or str(val).strip() == "":
        return None
    s = str(val).strip()
    if s in MONTH_RANK:
        return s
    dt = pd.to_datetime(s, errors="coerce")
    if pd.notna(dt):
        return dt.strftime("%y-%b")
    return s


def sort_months_by_sequence(months):
    unique_months = list(dict.fromkeys([str(m).strip() for m in months if pd.notna(m) and str(m).strip()]))
    return sorted(unique_months, key=lambda m: (MONTH_RANK.get(m, 9999), m))


def get_next_month_in_sequence(existing_months):
    ordered = sort_months_by_sequence(existing_months)
    if not ordered:
        return MONTH_SEQUENCE[0]
    last_m = ordered[-1]
    if last_m in MONTH_RANK:
        idx = MONTH_RANK[last_m]
        if idx + 1 < len(MONTH_SEQUENCE):
            return MONTH_SEQUENCE[idx + 1]
        return MONTH_SEQUENCE[-1]
    return MONTH_SEQUENCE[0]


def is_invalid_branch_row(val) -> bool:
    if pd.isna(val):
        return True
    return str(val).strip().lower() in {"", "branch name", "total"}


def get_all_report_components(df: pd.DataFrame) -> list:
    if df.empty:
        return []
    preferred_order = [norm_col(c) for c in REPORT_SUM_COLS]
    col_lookup = {norm_col(c): c for c in df.columns}

    ordered = []
    seen = set()
    for key in preferred_order:
        if key in col_lookup and key not in EXCLUDE_COMPARE_COLS:
            ordered.append(col_lookup[key])
            seen.add(key)

    for c in df.columns:
        key = norm_col(c)
        if key in seen or key in EXCLUDE_COMPARE_COLS:
            continue
        numeric_vals = pd.to_numeric(df[c], errors="coerce")
        if numeric_vals.notna().sum() > 0:
            ordered.append(c)
            seen.add(key)
    return ordered


def get_default_populated_month(df: pd.DataFrame, months_ordered: list) -> str:
    if df.empty or not months_ordered or "Month" not in df.columns:
        return months_ordered[-1] if months_ordered else ""

    valid_rows = df[~df["Branch Name"].apply(is_invalid_branch_row)].copy()
    check_cols = [
        c for c in [
            "Outstanding", "Member", "Borrower", "Disbursment",
            "Loan Collection", "Savings Balance", "Total Due",
        ]
        if c in valid_rows.columns
    ]
    if not check_cols:
        return months_ordered[-1]

    for c in check_cols:
        valid_rows[c] = pd.to_numeric(valid_rows[c], errors="coerce").fillna(0.0)

    populated = []
    for m in months_ordered:
        sub = valid_rows[valid_rows["Month"].astype(str) == str(m)]
        if not sub.empty and sub[check_cols].abs().to_numpy().sum() > 0:
            populated.append(m)

    return populated[-1] if populated else months_ordered[-1]


def parse_report_monthly_data(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()

    if "Month" in df.columns and "Branch Name" in df.columns:
        out = df.copy()
        out["Month"] = out["Month"].ffill().apply(format_month_label)
        out = out[out["Branch Name"].notna() & (out["Branch Name"].astype(str).str.strip().str.lower() != "branch name")]
        for col in get_all_report_components(out) + ["OTR", "PAR"]:
            if col in out.columns:
                out[col] = pd.to_numeric(out[col], errors="coerce").round(2)
        return out.reset_index(drop=True)

    header_idx = None
    for i in range(min(8, len(df))):
        row_vals = [str(x).strip() for x in df.iloc[i].tolist()]
        if "Branch Name" in row_vals or "Member" in row_vals:
            header_idx = i
            break

    if header_idx is None:
        return df

    raw_cols = [
        str(x).strip() if pd.notna(x) and str(x).strip() != "" else f"Col_{j}"
        for j, x in enumerate(df.iloc[header_idx])
    ]
    sub = df.iloc[header_idx + 1:].copy()
    sub.columns = raw_cols

    date_col = raw_cols[0]
    sub["Month"] = sub[date_col].ffill().apply(format_month_label)

    keep_cols = ["Month"] + [
        c for c in raw_cols[1:]
        if not str(c).startswith("Unnamed:") and not str(c).startswith("Col_")
    ]
    sub = sub[keep_cols].dropna(how="all")
    if "Branch Name" in sub.columns:
        sub = sub[
            sub["Branch Name"].notna()
            & (sub["Branch Name"].astype(str).str.strip() != "")
            & (sub["Branch Name"].astype(str).str.strip().str.lower() != "branch name")
        ]

    for col in get_all_report_components(sub) + ["OTR", "PAR"]:
        if col in sub.columns:
            sub[col] = pd.to_numeric(sub[col], errors="coerce").round(2)

    return sub.reset_index(drop=True)


def create_empty_month_block(month_label: str, template_cols=None) -> pd.DataFrame:
    base_cols = template_cols or (["Branch Name"] + REPORT_SUM_COLS + ["OTR", "PAR"])
    cols = [c for c in base_cols if c != "Month"]
    rows = []
    for br in DEFAULT_BRANCHES:
        row = {c: (br if c == "Branch Name" else 0.0) for c in cols}
        row["Month"] = month_label
        rows.append(row)
    return pd.DataFrame(rows)[["Month"] + cols]


def build_month_block_with_total(month_df: pd.DataFrame) -> pd.DataFrame:
    comp_cols = get_all_report_components(month_df)
    cols = [c for c in ["Branch Name"] + comp_cols + ["OTR", "PAR"] if c in month_df.columns or c == "Branch Name"]
    cols = list(dict.fromkeys(cols))

    block = month_df[[c for c in cols if c in month_df.columns]].copy()
    for c in comp_cols + ["OTR", "PAR"]:
        if c in block.columns:
            block[c] = pd.to_numeric(block[c], errors="coerce").fillna(0.0).round(2)

    if "Branch Name" in block.columns:
        block = block[~block["Branch Name"].apply(is_invalid_branch_row)].copy()

    if block.empty:
        block = create_empty_month_block("", cols).drop(columns=["Month"], errors="ignore")

    total_row = {"Branch Name": "Total"}
    for c in comp_cols:
        if c in block.columns:
            total_row[c] = round(float(block[c].sum()), 2)

    out_sum = float(block["Outstanding"].sum()) if "Outstanding" in block.columns else 0.0
    for rate_col in ["OTR", "PAR"]:
        if rate_col in block.columns:
            if out_sum > 0 and "Outstanding" in block.columns:
                total_row[rate_col] = round(float((block[rate_col] * block["Outstanding"]).sum() / out_sum), 2)
            else:
                total_row[rate_col] = round(float(block[rate_col].mean()), 2)

    return round_df_2(pd.concat([block, pd.DataFrame([total_row])], ignore_index=True), exclude_cols=["Branch Name"])


init_db()

# ---------------- Dashboard Switcher State ----------------
if "active_dashboard" not in st.session_state:
    st.session_state["active_dashboard"] = "report_dashboard"

# ---------------- Sidebar (File Manager Only) ----------------
st.sidebar.title("📁 ফাইল ম্যানেজার")
st.sidebar.subheader("📤 একসাথে ৩টি ফাইল আপলোড করুন")
bulk_files = st.sidebar.file_uploader(
    "৩টি Excel ফাইল একসাথে সিলেক্ট করুন (.xlsx)",
    type=["xlsx"],
    accept_multiple_files=True,
    key="bulk_3_files",
)

if bulk_files and st.sidebar.button("💾 সব ফাইল স্থায়ীভাবে সেভ করুন", type="primary"):
    saved = 0
    for uf in bulk_files:
        key = detect_file_key(uf.name)
        if key:
            save_excel_to_db(key, uf.name, uf)
            saved += 1
        else:
            st.sidebar.warning(f"চেনা যায়নি: {uf.name}")
    if saved:
        st.sidebar.success(f"✅ {saved}টি ফাইল সেভ হয়েছে!")
        st.rerun()

reg_df = get_registry()
uploaded_keys = reg_df["file_key"].tolist() if not reg_df.empty else []

st.sidebar.markdown("---")
st.sidebar.subheader("📌 সেভ করা ফাইলের অবস্থা")
for key, label in FILE_OPTIONS.items():
    if key in uploaded_keys:
        fname = reg_df.loc[reg_df["file_key"] == key, "file_name"].iloc[0]
        st.sidebar.markdown(f"✅ **{label}**\n\n`{fname}`")
    else:
        st.sidebar.markdown(f"⏳ **{label}** *(বাকি)*")

selected_key = st.session_state["active_dashboard"]
if selected_key in uploaded_keys:
    active_fname = reg_df.loc[reg_df["file_key"] == selected_key, "file_name"].iloc[0]
    st.sidebar.markdown("---")
    st.sidebar.download_button(
        "⬇️ আপডেট করা Excel ডাউনলোড",
        data=export_excel_bytes(selected_key),
        file_name=f"Updated_{active_fname}",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    with st.sidebar.expander("🗑️ ফাইল ডিলিট করুন"):
        if st.button("এই ফাইলটি মুছুন", key=f"del_{selected_key}"):
            delete_file(selected_key)
            st.rerun()

# ---------------- Main Body Switcher (Default: Khulshi Regional) ----------------
with st.container():
    col_title, col_dd = st.columns([5.5, 4.5], vertical_alignment="center")
    with col_title:
        st.markdown(
            """
            <div class="portal-bar">
                <p class="portal-title">📊 Khulshi Region Portal</p>
                <p class="portal-sub">ডিফল্ট: খুলশী রিজিওনাল — প্রয়োজন অনুযায়ী অন্য ড্যাশবোর্ড নির্বাচন করুন</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col_dd:
        selected_key = st.selectbox(
            "ড্যাশবোর্ড নির্বাচন করুন (Dropdown):",
            options=list(FILE_OPTIONS.keys()),
            index=list(FILE_OPTIONS.keys()).index(st.session_state["active_dashboard"]),
            format_func=lambda k: FILE_OPTIONS[k],
            key="body_dashboard_dropdown",
        )
        st.session_state["active_dashboard"] = selected_key

if selected_key not in uploaded_keys:
    st.info(
        "👈 বাম পাশের সাইডবার থেকে **একসাথে ৩টি ফাইল আপলোড করুন** ব্যবহার করে Excel ফাইলগুলো সেভ করুন "
        "(**খুলশী রিজিওনাল** ডিফল্ট হিসেবে নির্বাচিত আছে)।"
    )
    st.stop()

sheets = get_sheets(selected_key)

# ---------------- 1. Report Dashboard ----------------
if selected_key == "report_dashboard":
    st.markdown(
        """
        <div class="navy-banner">
            <h2>📊 খুলশী রিজিওনাল | পারফরম্যান্স ড্যাশবোর্ড</h2>
            <p>মাসিক ও ব্রাঞ্চ-ভিত্তিক বিশ্লেষণ (২৫-Jan থেকে ২৯-Dec), ক্লাউড-সুরক্ষিত সংরক্ষণ ও এডিট সুবিধা</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    t1, t2, t3, t4, t5 = st.tabs([
        "📌 একনজরে (Overview)",
        "⚖️ ২টি মাসের তুলনা",
        "📈 ট্রেন্ড চার্ট",
        "🏢 ব্রাঞ্চ বিশ্লেষণ",
        "📋 ডাটা টেবিল ও এডিট",
    ])

    input_sheet = "ডাটা ইনপুট" if "ডাটা ইনপুট" in sheets else sheets[-1]
    clean_sheet_key = "Clean_Monthly_Input"
    stored_clean = load_sheet(selected_key, clean_sheet_key)
    clean_df = (
        parse_report_monthly_data(stored_clean)
        if not stored_clean.empty
        else parse_report_monthly_data(load_sheet(selected_key, input_sheet))
    )
    months_ordered = sort_months_by_sequence(clean_df["Month"].tolist()) if (not clean_df.empty and "Month" in clean_df.columns) else []
    all_components = get_all_report_components(clean_df)

    with t1:
        st.subheader("মাসের মূল সূচকসমূহ (Region Total / Weighted Avg)")
        st.caption("OTR ও PAR সম্ভব হলে Outstanding-weighted average হিসেবে গণনা করা হয়েছে; বেস না থাকলে সাধারণ গড়।")

        if months_ordered:
            latest_filled = get_default_populated_month(clean_df, months_ordered)
            state_key = "overview_default_month"
            last_known_key = "overview_last_known_filled"

            if st.session_state.get(last_known_key) != latest_filled:
                st.session_state[state_key] = latest_filled
                st.session_state[last_known_key] = latest_filled

            current_sel = st.session_state.get(state_key, latest_filled)
            if current_sel not in months_ordered:
                current_sel = latest_filled

            sel_month = st.selectbox(
                "মাস নির্বাচন করুন",
                options=months_ordered,
                index=months_ordered.index(current_sel),
                key="overview_month_selectbox",
            )
            st.session_state[state_key] = sel_month

            mdf = clean_df[
                (clean_df["Month"].astype(str) == sel_month)
                & (~clean_df["Branch Name"].apply(is_invalid_branch_row))
            ].copy()

            for col in all_components + ["OTR", "PAR"]:
                if col in mdf.columns:
                    mdf[col] = pd.to_numeric(mdf[col], errors="coerce").fillna(0)

            out_sum = round(float(mdf["Outstanding"].sum()), 2) if "Outstanding" in mdf.columns else 0.0
            otr_val = round(
                float((mdf["OTR"] * mdf["Outstanding"]).sum() / out_sum)
                if out_sum > 0 and "OTR" in mdf.columns
                else float(mdf["OTR"].mean() if "OTR" in mdf.columns else 0.0),
                2,
            )
            par_val = round(
                float((mdf["PAR"] * mdf["Outstanding"]).sum() / out_sum)
                if out_sum > 0 and "PAR" in mdf.columns
                else float(mdf["PAR"].mean() if "PAR" in mdf.columns else 0.0),
                2,
            )

            r1 = st.columns(4)
            with r1[0]:
                kpi_card("মোট সদস্য (MEMBER)", f"{mdf['Member'].sum():,.2f}" if "Member" in mdf else "0.00", f"মাস: {sel_month}", "border-blue")
            with r1[1]:
                kpi_card("মোট ঋণী (BORROWER)", f"{mdf['Borrower'].sum():,.2f}" if "Borrower" in mdf else "0.00", f"মাস: {sel_month}", "border-teal")
            with r1[2]:
                kpi_card("মোট ঋণ স্থিতি (OUTSTANDING)", f"{out_sum:,.2f}", f"মাস: {sel_month}", "border-indigo")
            with r1[3]:
                kpi_card("মোট সঞ্চয় স্থিতি (SAVINGS)", f"{mdf['Savings Balance'].sum():,.2f}" if "Savings Balance" in mdf else "0.00", f"মাস: {sel_month}", "border-green")

            r2 = st.columns(4)
            with r2[0]:
                kpi_card("মোট বকেয়া (TOTAL DUE)", f"{mdf['Total Due'].sum():,.2f}" if "Total Due" in mdf else "0.00", f"মাস: {sel_month}", "border-amber")
            with r2[1]:
                kpi_card("OTR", f"{otr_val:.2f}%", f"মাস: {sel_month}", "border-green")
            with r2[2]:
                kpi_card("PAR", f"{par_val:.2f}%", f"মাস: {sel_month}", "border-red")
            with r2[3]:
                kpi_card("মোট বিতরণ (DISBURSEMENT)", f"{mdf['Disbursment'].sum():,.2f}" if "Disbursment" in mdf else "0.00", f"মাস: {sel_month}", "border-indigo")

            extra_cols = [
                c for c in all_components
                if norm_col(c) not in {
                    "member", "borrower", "outstanding", "savings balance",
                    "total due", "disbursment", "disbursement",
                }
            ]
            if extra_cols:
                st.markdown(f"#### অন্যান্য কম্পোনেন্ট (মাস: {sel_month})")
                borders = ["border-blue", "border-teal", "border-green", "border-amber", "border-red", "border-indigo"]
                for i in range(0, len(extra_cols), 4):
                    row_cols = st.columns(4)
                    for j, col_name in enumerate(extra_cols[i:i + 4]):
                        val = float(mdf[col_name].sum()) if col_name in mdf.columns else 0.0
                        with row_cols[j]:
                            kpi_card(
                                col_name.upper(),
                                f"{val:,.2f}",
                                f"মাস: {sel_month}",
                                borders[(i + j) % len(borders)],
                            )
        else:
            st.info("মাসিক ডাটা পাওয়া যায়নি।")

    with t2:
        if len(months_ordered) >= 2:
            c1, c2 = st.columns(2)
            m_base = c1.selectbox("Base Month", months_ordered, index=0)
            m_comp = c2.selectbox("Compare Month", months_ordered, index=len(months_ordered) - 1)
            base_sub = clean_df[(clean_df["Month"].astype(str) == m_base) & (~clean_df["Branch Name"].apply(is_invalid_branch_row))]
            comp_sub = clean_df[(clean_df["Month"].astype(str) == m_comp) & (~clean_df["Branch Name"].apply(is_invalid_branch_row))]

            st.caption(f"মোট কম্পোনেন্ট: {len(all_components)}")
            rows = []
            for col in all_components:
                v1 = round(float(pd.to_numeric(base_sub[col], errors="coerce").sum()), 2)
                v2 = round(float(pd.to_numeric(comp_sub[col], errors="coerce").sum()), 2)
                diff = round(v2 - v1, 2)
                pct = round((diff / v1 * 100), 2) if v1 else 0.0
                rows.append({"Component": col, m_base: v1, m_comp: v2, "Variance": diff, "Growth %": pct})
            comp_df = pd.DataFrame(rows)
            st.dataframe(
                format_2dec_style(comp_df, exclude_cols=["Component"], variance_cols=["Variance", "Growth %"]),
                use_container_width=True,
            )
            with st.expander("শিটের সব কলাম যাচাই করুন"):
                st.write(list(clean_df.columns))
        else:
            st.info("তুলনার জন্য অন্তত ২টি মাসের ডাটা প্রয়োজন।")

    with t3:
        if months_ordered and all_components:
            metric = st.selectbox("ট্রেন্ড দেখার সূচক", all_components)
            tdf = clean_df[~clean_df["Branch Name"].apply(is_invalid_branch_row)].copy()
            tdf[metric] = pd.to_numeric(tdf[metric], errors="coerce").fillna(0.0).round(2)
            grp = tdf.groupby("Month", sort=False)[metric].sum().reindex(months_ordered).dropna().round(2)
            st.line_chart(grp)

    with t4:
        if not clean_df.empty and "Branch Name" in clean_df.columns:
            branches = [b for b in clean_df["Branch Name"].dropna().unique() if not is_invalid_branch_row(b)]
            sel_br = st.selectbox("ব্রাঞ্চ নির্বাচন করুন", branches)
            br_df = clean_df[clean_df["Branch Name"] == sel_br].copy()
            br_df["_rank"] = br_df["Month"].map(lambda m: MONTH_RANK.get(str(m), 9999))
            br_df = br_df.sort_values("_rank").drop(columns=["_rank"])
            st.dataframe(format_2dec_style(br_df, exclude_cols=["Month", "Branch Name"]), use_container_width=True)

    with t5:
        st.subheader("মাস-ভিত্তিক ব্রাঞ্চ ডাটা টেবিল ও এডিট")
        next_month = get_next_month_in_sequence(months_ordered)

        col_btn1, col_btn2 = st.columns([2.5, 7.5])
        with col_btn1:
            if st.button(f"➕ Add Table ({next_month})", type="primary", use_container_width=True):
                template_cols = list(clean_df.columns) if not clean_df.empty else (["Month", "Branch Name"] + REPORT_SUM_COLS + ["OTR", "PAR"])
                new_block = create_empty_month_block(next_month, template_cols)
                combined = pd.concat([clean_df, new_block], ignore_index=True) if not clean_df.empty else new_block
                combined["_rank"] = combined["Month"].map(lambda m: MONTH_RANK.get(str(m), 9999))
                combined = combined.sort_values("_rank").drop(columns=["_rank"]).reset_index(drop=True)
                save_sheet(selected_key, clean_sheet_key, combined)
                st.success(f"✅ {next_month} মাসের টেবিল যুক্ত হয়েছে!")
                st.rerun()
        with col_btn2:
            st.caption(f"মাসের ক্রম: `25-Jan` → `29-Dec` | পরবর্তী যুক্ত হবে: **{next_month}**")

        if not months_ordered:
            st.info("কোনো মাসিক ডাটা নেই। ওপরের **Add Table** বাটনে ক্লিক করে `25-Jan` শুরু করুন।")
        else:
            filter_mode = st.radio("দেখার ধরন:", ["সব মাস (ব্লক আকারে)", "নির্দিষ্ট ১টি মাস এডিট"], horizontal=True)
            target_months = (
                months_ordered
                if filter_mode == "সব মাস (ব্লক আকারে)"
                else [st.selectbox("এডিট করার মাস", months_ordered, index=len(months_ordered) - 1)]
            )

            updated_blocks = []
            for m in target_months:
                m_df = clean_df[clean_df["Month"].astype(str) == m].copy()
                block_view = round_df_2(build_month_block_with_total(m_df), exclude_cols=["Branch Name"])
                col_cfg = build_dynamic_column_config(block_view, text_cols=["Branch Name"], min_width=95, max_width=260)

                left_col, right_col = st.columns([1.2, 8.8])
                with left_col:
                    st.markdown(f"### {m}")
                with right_col:
                    edited_block = st.data_editor(
                        block_view,
                        num_rows="dynamic",
                        use_container_width=False,
                        hide_index=True,
                        column_config=col_cfg,
                        key=f"block_editor_{m}",
                    )
                    branch_only = edited_block[~edited_block["Branch Name"].apply(is_invalid_branch_row)].copy()
                    branch_only = round_df_2(branch_only, exclude_cols=["Branch Name"])
                    branch_only.insert(0, "Month", m)
                    updated_blocks.append(branch_only)

            if st.button("💾 সব মাসের পরিবর্তন সেভ করুন", type="primary"):
                edited_map = {str(df_b["Month"].iloc[0]): df_b for df_b in updated_blocks if not df_b.empty}
                final_parts = []
                all_months = sort_months_by_sequence(list(set(months_ordered) | set(edited_map.keys())))
                for m in all_months:
                    if m in edited_map:
                        final_parts.append(edited_map[m])
                    else:
                        prev = clean_df[clean_df["Month"].astype(str) == m].copy()
                        prev = prev[~prev["Branch Name"].apply(is_invalid_branch_row)]
                        final_parts.append(prev)
                final_df = pd.concat(final_parts, ignore_index=True)
                save_sheet(selected_key, clean_sheet_key, final_df)
                st.session_state.pop("overview_last_known_filled", None)
                st.success("মাস-ভিত্তিক ডাটা ও Total হিসাব সেভ হয়েছে!")
                st.rerun()

# ---------------- 2. Budget Dashboard ----------------
elif selected_key == "budget_dashboard":
    st.markdown(
        """
        <div class="navy-banner">
            <h2>💰 খুলশী বাজেট ড্যাশবোর্ড (অর্থবছর ২০২৬–২৭)</h2>
            <p>টার্গেট ও অর্জন এডিট, তুলনা ও ভ্যারিয়েন্স, MoM গ্রাফ ও সব পার্ট সারসংক্ষেপ</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    t1, t2, t3, t4, t_chart, t5 = st.tabs([
        "✏️ টার্গেট এডিট",
        "🎯 অর্জন এডিট",
        "📋 তুলনা ও ভ্যারিয়েন্স",
        "📦 সব পার্ট সারসংক্ষেপ",
        "📈 গ্রাফ ও MoM চার্ট",
        "💾 এক্সপোর্ট",
    ])

    parts_df = load_sheet(selected_key, "Parts_Data") if "Parts_Data" in sheets else load_sheet(selected_key, sheets[0])
    part_names = parts_df["Part_Name"].dropna().unique().tolist() if "Part_Name" in parts_df.columns else []
    sel_part = st.selectbox("পার্ট নির্বাচন করুন", part_names) if part_names else None

    ach_key = "Budget_Achievement"
    auto_sync_key = "Budget_Ach_AutoSync"

    def is_auto_sync_enabled() -> bool:
        cfg = load_sheet(selected_key, auto_sync_key)
        if cfg.empty or "auto_sync" not in cfg.columns:
            return True
        return bool(cfg["auto_sync"].iloc[0])

    def set_auto_sync(enabled: bool):
        save_sheet(selected_key, auto_sync_key, pd.DataFrame({"auto_sync": [bool(enabled)]}))

    def get_effective_achievement_df(target_df: pd.DataFrame) -> pd.DataFrame:
        ach_stored = load_sheet(selected_key, ach_key)
        return target_df.copy() if ach_stored.empty else ach_stored

    def get_clean_part_view(df: pd.DataFrame, part_name: str) -> pd.DataFrame:
        if df.empty:
            return pd.DataFrame()
        sub = df[df["Part_Name"] == part_name].copy() if (part_name and "Part_Name" in df.columns) else df.copy()
        keep_cols = [
            c for c in ["Part_Seq", "Component"] + [col for col in df.columns if col.startswith("Col_")]
            if c in sub.columns and c not in HIDDEN_BUDGET_COLS
        ]
        view = sub[keep_cols].reset_index(drop=True).rename(columns=BUDGET_MONTH_MAP)
        for col in view.columns:
            if col not in {"Part_Seq", "Component"}:
                view[col] = pd.to_numeric(view[col], errors="coerce").round(2)
        return view

    def merge_part_edit_safely(base_df: pd.DataFrame, part_name: str, edited_part_df: pd.DataFrame) -> pd.DataFrame:
        if base_df.empty or not part_name or "Part_Name" not in base_df.columns:
            return edited_part_df.rename(columns=REVERSE_MONTH_MAP).copy()

        ed_internal = edited_part_df.rename(columns=REVERSE_MONTH_MAP).copy().reset_index(drop=True)
        orig_part_rows = base_df[base_df["Part_Name"] == part_name].copy().reset_index(drop=True)
        other_rows = base_df[base_df["Part_Name"] != part_name].copy()

        rebuilt_rows = []
        for i, ed_row in ed_internal.iterrows():
            row_dict = {}
            if i < len(orig_part_rows):
                for col in base_df.columns:
                    row_dict[col] = orig_part_rows.loc[i, col]
            else:
                for col in base_df.columns:
                    row_dict[col] = None
                row_dict["Part_Name"] = part_name
                if "Lookup_Key" in base_df.columns:
                    row_dict["Lookup_Key"] = f"{part_name}|{ed_row.get('Part_Seq', i + 1)}"

            for col in ed_internal.columns:
                if col not in HIDDEN_BUDGET_COLS and col in base_df.columns:
                    row_dict[col] = ed_row[col]
            rebuilt_rows.append(row_dict)

        rebuilt_df = pd.DataFrame(rebuilt_rows)
        final_cols = list(base_df.columns)
        for c in rebuilt_df.columns:
            if c not in final_cols:
                final_cols.append(c)
        return pd.concat([other_rows, rebuilt_df[final_cols]], ignore_index=True)

    auto_sync = is_auto_sync_enabled()

    with t1:
        st.subheader("টার্গেট এডিট")
        sync_toggle = st.checkbox(
            "টার্গেট সেভ করলে অর্জনও স্বয়ংক্রিয়ভাবে আপডেট হবে",
            value=auto_sync,
            key="budget_auto_sync_cb",
        )
        if sync_toggle != auto_sync:
            set_auto_sync(sync_toggle)
            auto_sync = sync_toggle

        tbl = get_clean_part_view(parts_df, sel_part)
        ed_target = st.data_editor(
            tbl,
            use_container_width=False,
            hide_index=True,
            column_config=build_dynamic_column_config(tbl, text_cols=["Component"], min_width=95, max_width=320),
            key="budget_target_ed",
        )
        if st.button("💾 টার্গেট সেভ করুন", type="primary"):
            updated_parts = merge_part_edit_safely(parts_df, sel_part, ed_target)
            save_sheet(selected_key, "Parts_Data", updated_parts)

            if auto_sync:
                current_ach = get_effective_achievement_df(updated_parts)
                updated_ach = merge_part_edit_safely(current_ach, sel_part, ed_target)
                save_sheet(selected_key, ach_key, updated_ach)
                st.success("টার্গেট ও অর্জন উভয়ই স্বয়ংক্রিয়ভাবে সেভ হয়েছে!")
            else:
                st.success("টার্গেট নিরাপদে সেভ হয়েছে!")
            st.rerun()

    with t2:
        st.subheader("অর্জন এডিট")
        ach_df = get_effective_achievement_df(parts_df)
        col_a, col_b = st.columns([3, 1])
        with col_a:
            if load_sheet(selected_key, ach_key).empty:
                st.caption("বর্তমানে মূল শিটের (Parts_Data) সংখ্যাই অর্জন হিসেবে দেখানো হচ্ছে।")
        with col_b:
            if st.button("🔄 টার্গেটের সাথে মিলিয়ে নিন", key="sync_ach_btn"):
                save_sheet(selected_key, ach_key, parts_df.copy())
                set_auto_sync(True)
                st.success("অর্জন টার্গেটের সাথে সিঙ্ক হয়েছে!")
                st.rerun()

        tbl_ach = get_clean_part_view(ach_df, sel_part)
        ed_ach = st.data_editor(
            tbl_ach,
            use_container_width=False,
            hide_index=True,
            column_config=build_dynamic_column_config(tbl_ach, text_cols=["Component"], min_width=95, max_width=320),
            key="budget_ach_ed",
        )
        if st.button("💾 অর্জন সেভ করুন", type="primary"):
            updated_ach = merge_part_edit_safely(ach_df, sel_part, ed_ach)
            save_sheet(selected_key, ach_key, updated_ach)
            set_auto_sync(False)
            st.success("অর্জন নিরাপদে সেভ হয়েছে!")
            st.rerun()

    with t3:
        st.subheader("তুলনা ও ভ্যারিয়েন্স")
        ach_df = get_effective_achievement_df(parts_df)
        if load_sheet(selected_key, ach_key).empty:
            st.caption("আলাদা অর্জন সেভ না থাকায় মূল শিটের (Parts_Data) মান দিয়ে তুলনা ও ভ্যারিয়েন্স দেখানো হচ্ছে।")

        t_sub = get_clean_part_view(parts_df, sel_part)
        a_sub = get_clean_part_view(ach_df, sel_part)
        month_cols = [c for c in BUDGET_MONTH_MAP.values() if c in t_sub.columns]
        base_cols = [c for c in ["Part_Seq", "Component"] if c in t_sub.columns]
        var_df = t_sub[base_cols].copy()
        for c in month_cols:
            tv = pd.to_numeric(t_sub[c], errors="coerce").fillna(0.0)
            av = pd.to_numeric(a_sub[c], errors="coerce").fillna(0.0) if c in a_sub.columns else tv
            var_df[c] = (av - tv).round(2)
        st.dataframe(
            format_2dec_style(var_df, exclude_cols=base_cols, variance_cols=month_cols),
            use_container_width=True,
        )

    with t4:
        st.subheader("সব পার্ট সারসংক্ষেপ")
        if "Part_Name" in parts_df.columns:
            num_cols = [c for c in parts_df.columns if c.startswith("Col_")]
            tmp = parts_df.copy()
            for c in num_cols:
                tmp[c] = pd.to_numeric(tmp[c], errors="coerce").fillna(0.0)
            summary_df = tmp.groupby("Part_Name", sort=False)[num_cols].sum().round(2).rename(columns=BUDGET_MONTH_MAP)
            st.dataframe(format_2dec_style(summary_df), use_container_width=True)

    with t_chart:
        st.subheader("বাজেট মাস-ওভার-মাস (MoM) অগ্রগতি ও চার্ট")
        ach_df = get_effective_achievement_df(parts_df)
        t_sub = get_clean_part_view(parts_df, sel_part)
        a_sub = get_clean_part_view(ach_df, sel_part)

        month_cols = [
            c for c in BUDGET_MONTH_MAP.values()
            if c in t_sub.columns and c != "মোট (বার্ষিক)"
        ]

        if month_cols and not t_sub.empty:
            comp_mode = st.radio(
                "চার্টের ধরন:",
                ["Target vs Achievement (Line)", "MoM Variance Bar", "Area Trend"],
                horizontal=True,
                key="budget_chart_mode",
            )

            target_series = t_sub[month_cols].apply(pd.to_numeric, errors="coerce").fillna(0.0).sum().round(2)
            ach_series = (
                a_sub[month_cols].apply(pd.to_numeric, errors="coerce").fillna(0.0).sum().round(2)
                if not a_sub.empty
                else target_series.copy()
            )
            var_series = (ach_series - target_series).round(2)
            mom_ach_growth = ach_series.diff().fillna(0.0).round(2)

            chart_df = pd.DataFrame({
                "Target": target_series,
                "Achievement": ach_series,
                "Variance (Ach - Tgt)": var_series,
                "MoM Achievement Change": mom_ach_growth,
            })

            if comp_mode == "Target vs Achievement (Line)":
                st.line_chart(chart_df[["Target", "Achievement"]], height=340)
            elif comp_mode == "MoM Variance Bar":
                st.bar_chart(chart_df[["Variance (Ach - Tgt)", "MoM Achievement Change"]], height=340)
            else:
                st.area_chart(chart_df[["Target", "Achievement"]], height=340)

            st.caption("মাসভিত্তিক Target, Achievement, Variance ও MoM পরিবর্তনের সারণী (২ ডিজিট):")
            st.dataframe(
                format_2dec_style(
                    chart_df.reset_index().rename(columns={"index": "মাস"}),
                    exclude_cols=["মাস"],
                    variance_cols=["Variance (Ach - Tgt)", "MoM Achievement Change"],
                ),
                use_container_width=True,
            )

        if "Part_Name" in parts_df.columns:
            st.markdown("---")
            st.subheader("সব পার্টের মাসিক তুলনা (Area Chart)")
            num_cols = [
                c for c in parts_df.columns
                if c.startswith("Col_") and BUDGET_MONTH_MAP.get(c) != "মোট (বার্ষিক)"
            ]
            if num_cols:
                tmp = parts_df.copy()
                for c in num_cols:
                    tmp[c] = pd.to_numeric(tmp[c], errors="coerce").fillna(0.0)
                part_trend = (
                    tmp.groupby("Part_Name", sort=False)[num_cols]
                    .sum()
                    .rename(columns=BUDGET_MONTH_MAP)
                    .T
                    .round(2)
                )
                st.area_chart(part_trend, height=320)

    with t5:
        st.download_button(
            "⬇️ বাজেট Excel এক্সপোর্ট করুন",
            data=export_excel_bytes(selected_key),
            file_name=f"Export_{active_fname}",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

# ---------------- 3. Product-Wise OTR, PAR & CRR Dashboard ----------------
elif selected_key == "otr_par_crr":
    st.title("📊 12-Month Product-Wise OTR, PAR & CRR Dashboard")

    t1, t2, t3, t4 = st.tabs([
        "📅 ১২ মাসের ম্যাট্রিক্স",
        "⚖️ যেকোনো ২ মাসের তুলনা",
        "📝 মাসভিত্তিক ডাটা এডিট",
        "📈 MoM গ্রাফ ও চার্ট",
    ])

    m1_df = load_sheet(selected_key, "Month_1_Input") if "Month_1_Input" in sheets else pd.DataFrame()
    m2_df = load_sheet(selected_key, "Month_2_Input") if "Month_2_Input" in sheets else pd.DataFrame()

    def extract_products(df: pd.DataFrame):
        if df.empty:
            return []
        col0 = df.columns[0]
        vals = [str(x).strip() for x in df[col0].dropna().tolist()]
        skip = {"মাসের নাম (Month):", "Product Name", "nan", ""}
        prods = [v for v in vals if v not in skip and not v.startswith("DATA INPUT")]
        return list(dict.fromkeys(prods))

    products = extract_products(m1_df) or extract_products(m2_df) or [
        "AGROSOR", "AGROSOR-CES", "AGROSOR-MDP", "AGROSOR-MFCE",
        "BUNIAD", "JAGORON", "PURE-IT", "SAHOS", "SHOPAN",
    ]

    matrix_key = "Matrix_12M_Data"
    mat_df = load_sheet(selected_key, matrix_key)
    if mat_df.empty:
        rows = []
        for metric in ["PAR", "OTR", "CRR"]:
            for prod in products:
                row = {"Metric": metric, "Product Name": prod}
                for m in MONTHS_12:
                    row[m] = 0.0
                rows.append(row)
        mat_df = pd.DataFrame(rows)
        save_sheet(selected_key, matrix_key, mat_df)

    with t1:
        metric_sel = st.radio("মেট্রিক নির্বাচন করুন:", ["PAR", "OTR", "CRR"], horizontal=True)
        sub = mat_df[mat_df["Metric"] == metric_sel][["Product Name"] + MONTHS_12].copy()
        for m in MONTHS_12:
            sub[m] = pd.to_numeric(sub[m], errors="coerce").fillna(0.0).round(2)
        st.dataframe(sub.style.format({m: "{:.2f}%" for m in MONTHS_12}), use_container_width=True, height=500)

    with t2:
        c1, c2, c3 = st.columns(3)
        m_a = c1.selectbox("মাস ১", MONTHS_12, index=4)
        m_b = c2.selectbox("মাস ২", MONTHS_12, index=5)
        met_c = c3.selectbox("মেট্রিক", ["PAR", "OTR", "CRR"])
        sub = mat_df[mat_df["Metric"] == met_c][["Product Name", m_a, m_b]].copy()
        v_a = pd.to_numeric(sub[m_a], errors="coerce").fillna(0.0)
        v_b = pd.to_numeric(sub[m_b], errors="coerce").fillna(0.0)
        sub[m_a] = v_a.round(2)
        sub[m_b] = v_b.round(2)
        sub["Difference"] = (v_b - v_a).round(2)
        st.dataframe(
            format_2dec_style(sub, exclude_cols=["Product Name"], variance_cols=["Difference"]),
            use_container_width=True,
        )

    with t3:
        met_e = st.selectbox("এডিট করার মেট্রিক", ["PAR", "OTR", "CRR"], key="met_edit_sel")
        sub_e = mat_df[mat_df["Metric"] == met_e][["Product Name"] + MONTHS_12].copy()
        for m in MONTHS_12:
            sub_e[m] = pd.to_numeric(sub_e[m], errors="coerce").fillna(0.0).round(2)
        edited_mat = st.data_editor(
            sub_e,
            use_container_width=False,
            hide_index=True,
            column_config=build_dynamic_column_config(sub_e, text_cols=["Product Name"], min_width=95, max_width=210),
            key="mat_editor",
        )
        if st.button("💾 ১২ মাসের ম্যাট্রিক্স সেভ করুন", type="primary"):
            for m in MONTHS_12:
                edited_mat[m] = pd.to_numeric(edited_mat[m], errors="coerce").fillna(0.0).round(2)
            edited_mat["Metric"] = met_e
            others = mat_df[mat_df["Metric"] != met_e]
            new_mat = pd.concat([others, edited_mat[mat_df.columns]], ignore_index=True)
            save_sheet(selected_key, matrix_key, new_mat)
            st.success("ম্যাট্রিক্স সেভ হয়েছে!")
            st.rerun()

    with t4:
        st.subheader("OTR, PAR ও CRR — মাস-ওভার-মাস (MoM) অগ্রগতি")
        c_met, c_prod, c_type = st.columns([2, 3, 2])
        met_g = c_met.selectbox("মেট্রিক", ["OTR", "PAR", "CRR"], key="mom_graph_metric")
        prod_choices = ["সব প্রোডাক্টের গড় (Average)"] + sorted(mat_df["Product Name"].dropna().unique().tolist())
        prod_g = c_prod.selectbox("প্রোডাক্ট নির্বাচন করুন", prod_choices, key="mom_graph_product")
        graph_type = c_type.selectbox("চার্টের ধরন", ["Line Chart", "Bar Chart", "Area Chart"], key="mom_graph_type")

        sub_g = mat_df[mat_df["Metric"] == met_g][["Product Name"] + MONTHS_12].copy()
        for m in MONTHS_12:
            sub_g[m] = pd.to_numeric(sub_g[m], errors="coerce").fillna(0.0)

        if prod_g == "সব প্রোডাক্টের গড় (Average)":
            series_m = sub_g[MONTHS_12].mean().round(2)
        else:
            row_p = sub_g[sub_g["Product Name"] == prod_g]
            series_m = row_p[MONTHS_12].iloc[0].round(2) if not row_p.empty else pd.Series(0.0, index=MONTHS_12)

        mom_diff = series_m.diff().fillna(0.0).round(2)
        mom_df = pd.DataFrame({
            f"{met_g} (%)": series_m,
            "MoM Change (% pts)": mom_diff,
        })

        if graph_type == "Line Chart":
            st.line_chart(mom_df[[f"{met_g} (%)"]], height=320)
        elif graph_type == "Bar Chart":
            st.bar_chart(mom_df[[f"{met_g} (%)", "MoM Change (% pts)"]], height=320)
        else:
            st.area_chart(mom_df[[f"{met_g} (%)"]], height=320)

        st.markdown("#### MoM পরিবর্তন সারণী")
        mom_tbl = mom_df.reset_index().rename(columns={"index": "Month"})
        st.dataframe(
            format_2dec_style(mom_tbl, exclude_cols=["Month"], variance_cols=["MoM Change (% pts)"]),
            use_container_width=True,
        )

        st.markdown("---")
        st.subheader("সব প্রোডাক্টের মাসভিত্তিক তুলনা")
        sel_month_bar = st.selectbox("তুলনার মাস", MONTHS_12, index=5, key="prod_bar_month")
        bar_df = sub_g[["Product Name", sel_month_bar]].set_index("Product Name").round(2)
        st.bar_chart(bar_df, height=300)
