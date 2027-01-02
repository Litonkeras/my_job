import hmac
import io
import json
import os
import re
import sqlite3
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Khulshi Region Portal",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

DATA_DIR = "saved_data"
DB_PATH = os.path.join(DATA_DIR, "khulshi_unified.db")
os.makedirs(DATA_DIR, exist_ok=True)

FILE_OPTIONS = {
    "report_dashboard": "1. খুলশী রিজিওনাল পারফরম্যান্স ড্যাশবোর্ড",
    "budget_dashboard": "2. খুলশী বাজেট ড্যাশবোর্ড",
    "otr_par_crr": "3. প্রোডাক্ট-ভিত্তিক OTR, PAR ও CRR ড্যাশবোর্ড",
}

ALL_METRICS = ["PAR", "OTR", "CRR"]
RATE_METRIC_KEYS = {"otr", "par", "crr"}

OPENING_BUDGET_LABEL = "পূর্বের স্থিতি (জুন ’২৬)"
ANNUAL_BUDGET_LABEL = "মোট (বার্ষিক বাজেট)"

BUDGET_MONTH_MAP = {
    "Col_2": OPENING_BUDGET_LABEL,
    "Col_3": "জুলাই ’২৬ (বাজেট শুরু)",
    "Col_4": "আগস্ট ’২৬",
    "Col_5": "সেপ্টেম্বর ’২৬",
    "Col_6": "অক্টোবর ’২৬",
    "Col_7": "নভেম্বর ’২৬",
    "Col_8": "ডিসেম্বর ’২৬",
    "Col_9": "জানুয়ারি ’২৭",
    "Col_10": "ফেব্রুয়ারি ’২৭",
    "Col_11": "মার্চ ’২৭",
    "Col_12": "এপ্রিল ’২৭",
    "Col_13": "মে ’২৭",
    "Col_14": "জুন ’২৭",
    "Col_15": ANNUAL_BUDGET_LABEL,
}
REVERSE_MONTH_MAP = {v: k for k, v in BUDGET_MONTH_MAP.items()}
HIDDEN_BUDGET_COLS = {"ID", "ক্রমিক", "Lookup_Key"}

MONTHS_12 = [
    "July", "August", "September", "October", "November", "December",
    "January", "February", "March", "April", "May", "June",
]

MONTH_ALIASES = {
    "jan": "January", "january": "January",
    "feb": "February", "february": "February",
    "mar": "March", "march": "March",
    "apr": "April", "april": "April",
    "may": "May",
    "jun": "June", "june": "June",
    "jul": "July", "july": "July",
    "aug": "August", "august": "August",
    "sep": "September", "september": "September",
    "oct": "October", "october": "October",
    "nov": "November", "november": "November",
    "dec": "December", "december": "December",
}

REPORT_SUM_COLS = [
    "Samity", "Member", "Borrower", "Disbursment", "Loan Collection",
    "Outstanding", "Savings Collection", "Savings Refund", "Savings Balance",
    "Due", "Total Due", "STD", "Total Income", "Total Expense", "Profit",
    "OTR", "PAR", "CRR",
]

# OTR, PAR, CRR সহ সব কম্পোনেন্ট তুলনা টেবিলে রাখা হয়েছে
EXCLUDE_COMPARE_COLS = {
    "month", "branch name", "date", "sl", "id", "ক্রমিক", "_rank",
}

# যেসব সূচক কমলে ভালো (সবুজ) ও বাড়লে খারাপ (লাল)
NEGATIVE_IS_GOOD_KEYS = {
    "par",
    "due",
    "total due",
    "total expense",
    "savings refund",
}

DEFAULT_BRANCHES = [
    "Baijid Bostami",
    "Bondoetila",
    "Shantirhat",
    "Khulshi",
    "Madarbari",
    "Chandgaon",
]

DEFAULT_PRODUCTS = [
    "AGROSOR", "AGROSOR-CES", "AGROSOR-MDP", "AGROSOR-MFCE",
    "BUNIAD", "JAGORON", "PURE-IT", "SAHOS", "SHOPAN",
    "SUFOLON", "AG-SL", "AGRICULTURE", "MWL", "SDI-CDRL",
]

PRODUCT_HEADER_TOKENS = (
    "product", "প্রোডাক্ট", "scheme", "loan product", "loan type", "category", "শাখা", "branch"
)


def build_month_sequence_25_to_29():
    month_abbrs = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    return [f"{year}-{m}" for year in range(25, 30) for m in month_abbrs]


MONTH_SEQUENCE = build_month_sequence_25_to_29()
MONTH_RANK = {m: i for i, m in enumerate(MONTH_SEQUENCE)}

# ---------------- Responsive Styling ----------------
st.markdown(
    """
<style>
.portal-bar {
    background: #f8fafc;
    border: 1px solid #e2e8f0;
    border-radius: 12px;
    padding: 12px 18px;
    margin-bottom: 12px;
}
.portal-title {
    font-size: 21px;
    font-weight: 800;
    color: #0b2568;
    margin: 0;
    line-height: 1.2;
}
.portal-sub {
    font-size: 12.5px;
    color: #475569;
    margin: 3px 0 0 0;
}
.navy-banner {
    background: linear-gradient(90deg, #0b2568 0%, #163a8a 100%);
    color: #ffffff;
    padding: 18px 22px;
    border-radius: 12px;
    margin-bottom: 14px;
}
.navy-banner h2 {
    margin: 0;
    font-size: clamp(20px, 2.5vw, 28px);
    font-weight: 700;
    color: #ffffff;
}
.navy-banner p {
    margin: 6px 0 0 0;
    font-size: 13.5px;
    color: #dce6ff;
}
.kpi-card {
    background: #ffffff;
    border: 1px solid #e5e7eb;
    border-radius: 10px;
    padding: 13px 15px;
    box-shadow: 0 2px 6px rgba(0,0,0,0.04);
    margin-bottom: 10px;
    min-height: 104px;
}
.kpi-title {
    font-size: 11.5px;
    font-weight: 700;
    color: #3b5998;
    text-transform: uppercase;
    word-break: break-word;
}
.kpi-val {
    font-size: clamp(18px, 1.8vw, 25px);
    font-weight: 800;
    color: #111827;
    margin: 4px 0;
}
.kpi-sub {
    font-size: 11.5px;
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
@media (max-width: 768px) {
    .kpi-card { padding: 11px 12px; min-height: auto; }
    .navy-banner { padding: 14px 16px; }
}
</style>
""",
    unsafe_allow_html=True,
)


# ---------------- Auth Helpers ----------------
def is_editor_authenticated() -> bool:
    return bool(st.session_state.get("editor_auth_ok", False))


def get_auth_config():
    try:
        if "auth" not in st.secrets:
            return "", "", "Streamlit Secrets-এ `[auth]` সেকশন পাওয়া যায়নি।"
        auth_cfg = st.secrets["auth"]
        user = str(auth_cfg.get("editor_user", "")).strip()
        pwd = str(auth_cfg.get("editor_pass", ""))
        if not user or not pwd:
            return "", "", "`[auth]`-এ `editor_user` ও `editor_pass` উভয়ই থাকতে হবে।"
        return user, pwd, ""
    except Exception as exc:
        return "", "", f"Secrets পড়তে সমস্যা হয়েছে: {exc}"


def verify_editor_credentials(username: str, password: str) -> tuple[bool, str]:
    expected_user, expected_pass, err = get_auth_config()
    if err:
        return False, err
    ok = hmac.compare_digest(username.strip(), expected_user) and hmac.compare_digest(password, expected_pass)
    return (True, "") if ok else (False, "ভুল Editor ID বা Password।")


def render_editor_login_form(scope_key: str, label: str = "Editor মোড"):
    _, _, err = get_auth_config()
    if err:
        st.warning(f"Editor লগইন সক্রিয় নয়: {err}")
        return
    st.info(f"🔒 {label} চালু করতে Editor ID ও Password দিন।")
    with st.form(f"login_form_{scope_key}", clear_on_submit=False):
        u = st.text_input("Editor ID", key=f"user_{scope_key}")
        p = st.text_input("Password", type="password", key=f"pass_{scope_key}")
        if st.form_submit_button("🔓 লগইন করুন", type="primary", use_container_width=True):
            ok, msg = verify_editor_credentials(u, p)
            if ok:
                st.session_state["editor_auth_ok"] = True
                st.session_state["show_editor_login"] = False
                st.success("Editor মোড চালু হয়েছে!")
                st.rerun()
            else:
                st.error(msg)


# ---------------- Helpers ----------------
def norm_col(name: str) -> str:
    return " ".join(str(name).strip().lower().split())


def sanitize_sheet_name(name: str) -> str:
    cleaned = re.sub(r'[\\/?*\[\]:]', "_", str(name)).strip()
    return (cleaned or "Sheet")[:31]


def _dedupe_columns(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df.copy()
    seen, new_cols = {}, []
    for c in df.columns:
        base = str(c).strip() or "Col"
        cnt = seen.get(base, 0)
        new_cols.append(base if cnt == 0 else f"{base}_{cnt}")
        seen[base] = cnt + 1
    out = df.copy()
    out.columns = new_cols
    return out


def _as_series(df: pd.DataFrame, col: str) -> pd.Series:
    val = df[col]
    return val.iloc[:, 0] if isinstance(val, pd.DataFrame) else val


def clean_numeric_series(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")
    cleaned = (
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("%", "", regex=False)
        .str.strip()
    )
    cleaned = cleaned.replace({"": None, "-": None, "N/A": None, "na": None, "#DIV/0!": None})
    return pd.to_numeric(cleaned, errors="coerce")


def round_df_2(df: pd.DataFrame, exclude_cols=None) -> pd.DataFrame:
    if df.empty:
        return df.copy()
    out = _dedupe_columns(df)
    exclude = set(exclude_cols or [])
    for col in out.columns:
        if col in exclude:
            continue
        s = _as_series(out, col)
        if pd.api.types.is_numeric_dtype(s):
            out[col] = pd.to_numeric(s, errors="coerce").round(2)
    return out


def get_variance_style(val, component_name: str = ""):
    try:
        num = float(val)
    except Exception:
        return ""
    if num == 0:
        return ""

    key = norm_col(component_name)
    inverse = key in NEGATIVE_IS_GOOD_KEYS
    is_good = (num < 0) if inverse else (num > 0)

    if is_good:
        return "background-color: #dcfce7; color: #166534; font-weight: 600;"
    return "background-color: #fee2e2; color: #991b1b; font-weight: 600;"


def color_variance(val, component_name: str = ""):
    return get_variance_style(val, component_name)


def format_2dec_style(
    df: pd.DataFrame,
    exclude_cols=None,
    variance_cols=None,
    component_col: str | None = "Component",
):
    safe_df = _dedupe_columns(df)
    exclude = set(exclude_cols or [])
    num_cols = [
        c for c in safe_df.columns
        if c not in exclude and pd.api.types.is_numeric_dtype(_as_series(safe_df, c))
    ]
    fmt_map = {c: "{:.2f}" for c in num_cols}
    styler = safe_df.style.format(fmt_map, na_rep="0.00")
    if variance_cols:
        valid_var = [c for c in variance_cols if c in safe_df.columns]
        if valid_var:
            if component_col and component_col in safe_df.columns:
                col_list = list(safe_df.columns)
                def _apply_row_variance(row):
                    styles = [""] * len(row)
                    comp_name = row.get(component_col, "")
                    for col in valid_var:
                        styles[col_list.index(col)] = get_variance_style(row[col], comp_name)
                    return styles
                styler = styler.apply(_apply_row_variance, axis=1)
            else:
                styler = styler.map(lambda v: get_variance_style(v, ""), subset=valid_var)
    return styler


def build_dynamic_column_config(df: pd.DataFrame, text_cols=None, min_width=90, max_width=320):
    safe_df = _dedupe_columns(df)
    text_set = set(text_cols or [])
    col_cfg = {}
    for col in safe_df.columns:
        col_str = str(col)
        header_len = len(col_str)
        max_val_len = 0
        series = _as_series(safe_df, col)
        if not safe_df.empty:
            if pd.api.types.is_numeric_dtype(series) and col_str not in text_set:
                formatted = series.fillna(0).map(lambda v: f"{float(v):,.2f}")
                max_val_len = int(formatted.str.len().max() or 0)
            else:
                formatted = series.fillna("").astype(str)
                max_val_len = int(formatted.str.len().max() or 0)
        width = max(min_width, min(max_width, int(max(header_len, max_val_len) * 9.5 + 48)))
        if col_str in text_set or (not safe_df.empty and not pd.api.types.is_numeric_dtype(series)):
            col_cfg[col_str] = st.column_config.TextColumn(label=col_str, width=width)
        else:
            col_cfg[col_str] = st.column_config.NumberColumn(label=col_str, width=width, format="%.2f")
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


def safe_weighted_rate(df: pd.DataFrame, rate_col: str, weight_col: str = "Outstanding") -> float:
    if df.empty or rate_col not in df.columns:
        return 0.0
    rates = clean_numeric_series(_as_series(df, rate_col))
    if weight_col in df.columns:
        weights = clean_numeric_series(_as_series(df, weight_col)).fillna(0.0)
        valid = rates.notna() & (weights > 0)
        w_sum = float(weights[valid].sum())
        if w_sum > 0:
            return round(float((rates[valid] * weights[valid]).sum() / w_sum), 2)
    return round(float(rates.dropna().mean()), 2) if rates.notna().any() else 0.0


# ---------------- Database & Safe Snapshot Helpers ----------------
def get_conn():
    return sqlite3.connect(DB_PATH, timeout=30.0, check_same_thread=False)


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
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS backup_snapshots (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            file_key TEXT,
            reason TEXT,
            payload_json TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    conn.commit()
    conn.close()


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
    safe_sheet = sanitize_sheet_name(sheet_name)
    conn = get_conn()
    try:
        df = pd.read_sql(f'SELECT * FROM "{file_key}__{safe_sheet}"', conn)
        df = _dedupe_columns(df)
    except Exception:
        df = pd.DataFrame()
    conn.close()
    return df


def save_sheet(file_key: str, sheet_name: str, df: pd.DataFrame, file_name: str | None = None):
    safe_sheet = sanitize_sheet_name(sheet_name)
    safe_df = _dedupe_columns(df)
    conn = get_conn()
    safe_df.to_sql(f"{file_key}__{safe_sheet}", conn, if_exists="replace", index=False)
    conn.execute(
        """
        INSERT OR IGNORE INTO file_registry (file_key, file_name, updated_at)
        VALUES (?, ?, CURRENT_TIMESTAMP)
        """,
        (file_key, file_name or f"{file_key}.xlsx"),
    )
    if file_name:
        conn.execute(
            "UPDATE file_registry SET file_name = ?, updated_at = CURRENT_TIMESTAMP WHERE file_key = ?",
            (file_name, file_key),
        )
    else:
        conn.execute(
            "UPDATE file_registry SET updated_at = CURRENT_TIMESTAMP WHERE file_key = ?",
            (file_key,),
        )
    conn.commit()
    conn.close()


def export_snapshot_json_bytes(file_key: str) -> bytes:
    sheets = get_sheets(file_key)
    data = {s: load_sheet(file_key, s).to_dict(orient="records") for s in sheets}
    payload = {"file_key": file_key, "sheets": data}
    return json.dumps(payload, ensure_ascii=False, indent=2, default=str).encode("utf-8")


def create_snapshot(file_key: str, reason: str = "auto_backup"):
    payload = export_snapshot_json_bytes(file_key).decode("utf-8")
    conn = get_conn()
    conn.execute(
        "INSERT INTO backup_snapshots (file_key, reason, payload_json) VALUES (?, ?, ?)",
        (file_key, reason, payload),
    )
    conn.execute(
        """
        DELETE FROM backup_snapshots
        WHERE file_key = ? AND id NOT IN (
            SELECT id FROM backup_snapshots WHERE file_key = ? ORDER BY id DESC LIMIT 10
        )
        """,
        (file_key, file_key),
    )
    conn.commit()
    conn.close()


def restore_snapshot_from_json(file_key: str, payload_text: str):
    obj = json.loads(payload_text)
    sheets_map = obj.get("sheets", obj)
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE ?", (f"{file_key}__%",))
    for (tbl,) in cur.fetchall():
        cur.execute(f'DROP TABLE IF EXISTS "{tbl}"')
    for s_name, rows in sheets_map.items():
        safe_s = sanitize_sheet_name(s_name)
        df = _dedupe_columns(pd.DataFrame(rows))
        df.to_sql(f"{file_key}__{safe_s}", conn, if_exists="replace", index=False)
    conn.execute(
        "INSERT OR REPLACE INTO file_registry (file_key, file_name, updated_at) VALUES (?, ?, CURRENT_TIMESTAMP)",
        (file_key, obj.get("file_name", f"{file_key}.xlsx")),
    )
    conn.commit()
    conn.close()


# ---------------- Parsers & Sequence Helpers ----------------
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


def is_invalid_branch_row(val) -> bool:
    if pd.isna(val):
        return True
    return str(val).strip().lower() in {"", "branch name", "total"}


def get_all_report_components(df: pd.DataFrame) -> list:
    if df.empty:
        return []
    safe_df = _dedupe_columns(df)
    preferred_order = [norm_col(c) for c in REPORT_SUM_COLS]
    col_lookup = {norm_col(c): c for c in safe_df.columns}
    ordered, seen = [], set()
    for key in preferred_order:
        if key in col_lookup and key not in EXCLUDE_COMPARE_COLS:
            ordered.append(col_lookup[key])
            seen.add(key)
    for c in safe_df.columns:
        key = norm_col(c)
        if key in seen or key in EXCLUDE_COMPARE_COLS:
            continue
        series = clean_numeric_series(_as_series(safe_df, c))
        if series.notna().sum() > 0:
            ordered.append(c)
            seen.add(key)
    return ordered


def get_default_populated_month(df: pd.DataFrame, months_ordered: list) -> str:
    if df.empty or not months_ordered or "Month" not in df.columns or "Branch Name" not in df.columns:
        return months_ordered[-1] if months_ordered else ""
    safe_df = _dedupe_columns(df)
    valid_rows = safe_df[~_as_series(safe_df, "Branch Name").apply(is_invalid_branch_row)].copy()
    check_cols = [
        c for c in ["Outstanding", "Member", "Borrower", "Disbursment", "Loan Collection", "Savings Balance", "Total Due"]
        if c in valid_rows.columns
    ]
    if not check_cols:
        return months_ordered[-1]
    for c in check_cols:
        valid_rows[c] = clean_numeric_series(_as_series(valid_rows, c)).fillna(0.0)
    populated = [
        m for m in months_ordered
        if not valid_rows[_as_series(valid_rows, "Month").astype(str) == str(m)].empty
        and valid_rows[_as_series(valid_rows, "Month").astype(str) == str(m)][check_cols].abs().to_numpy().sum() > 0
    ]
    return populated[-1] if populated else months_ordered[-1]


def parse_report_monthly_data(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()
    safe_df = _dedupe_columns(df)

    if "Month" in safe_df.columns and "Branch Name" in safe_df.columns:
        out = safe_df.copy()
        out["Month"] = _as_series(out, "Month").ffill().apply(format_month_label)
        br_s = _as_series(out, "Branch Name").astype(str).str.strip()
        out = out[_as_series(out, "Branch Name").notna() & (br_s != "") & (br_s.str.lower() != "branch name")]
        for col in get_all_report_components(out) + ["OTR", "PAR", "CRR"]:
            if col in out.columns:
                out[col] = clean_numeric_series(_as_series(out, col)).round(2)
        return _dedupe_columns(out).reset_index(drop=True)

    header_idx = None
    for i in range(min(12, len(safe_df))):
        row_vals = [str(x).strip() for x in safe_df.iloc[i].tolist()]
        if "Branch Name" in row_vals or "Member" in row_vals:
            header_idx = i
            break
    if header_idx is None:
        return pd.DataFrame()

    raw_cols, seen_headers = [], {}
    for j, x in enumerate(safe_df.iloc[header_idx]):
        base = str(x).strip() if pd.notna(x) and str(x).strip() != "" else f"Col_{j}"
        cnt = seen_headers.get(base, 0)
        raw_cols.append(base if cnt == 0 else f"{base}_{cnt}")
        seen_headers[base] = cnt + 1

    sub = safe_df.iloc[header_idx + 1:].copy()
    sub.columns = raw_cols
    sub = _dedupe_columns(sub)
    sub["Month"] = _as_series(sub, raw_cols[0]).ffill().apply(format_month_label)

    keep_cols = ["Month"] + [
        c for c in raw_cols[1:]
        if not str(c).startswith("Unnamed:") and not str(c).startswith("Col_")
    ]
    keep_cols = [c for c in dict.fromkeys(keep_cols) if c in sub.columns]
    sub = sub[keep_cols].dropna(how="all")

    if "Branch Name" in sub.columns:
        br_s = _as_series(sub, "Branch Name").astype(str).str.strip()
        sub = sub[_as_series(sub, "Branch Name").notna() & (br_s != "") & (br_s.str.lower() != "branch name")]

    for col in get_all_report_components(sub) + ["OTR", "PAR", "CRR"]:
        if col in sub.columns:
            sub[col] = clean_numeric_series(_as_series(sub, col)).round(2)

    return _dedupe_columns(sub).reset_index(drop=True)


def parse_budget_parts_data(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()
    safe_df = _dedupe_columns(df)
    if {"Part_Name", "Component"}.issubset(safe_df.columns):
        out = safe_df.copy()
        out["Part_Name"] = _as_series(out, "Part_Name").ffill().astype(str).str.strip()
        out = out[out["Part_Name"] != ""]
        if "Part_Seq" not in out.columns:
            out["Part_Seq"] = out.groupby("Part_Name").cumcount() + 1
        return out.reset_index(drop=True)

    header_idx = None
    for i in range(min(10, len(safe_df))):
        row_vals = [norm_col(x) for x in safe_df.iloc[i].tolist()]
        if "part_name" in row_vals or "component" in row_vals:
            header_idx = i
            break
    if header_idx is None:
        return pd.DataFrame()

    headers = [str(x).strip() if pd.notna(x) and str(x).strip() != "" else f"Col_{j}" for j, x in enumerate(safe_df.iloc[header_idx])]
    sub = _dedupe_columns(safe_df.iloc[header_idx + 1:].copy())
    sub.columns = _dedupe_columns(pd.DataFrame(columns=headers)).columns[:len(sub.columns)]
    if {"Part_Name", "Component"}.issubset(sub.columns):
        sub["Part_Name"] = _as_series(sub, "Part_Name").ffill().astype(str).str.strip()
        sub = sub[sub["Part_Name"] != ""]
        if "Part_Seq" not in sub.columns:
            sub["Part_Seq"] = sub.groupby("Part_Name").cumcount() + 1
        return sub.reset_index(drop=True)
    return pd.DataFrame()


def _to_percent_number(val) -> float | None:
    if pd.isna(val):
        return None
    s = str(val).strip().replace("%", "").replace(",", "")
    if not s or s.lower() in {"-", "na", "n/a", "null", "none"}:
        return None
    num = pd.to_numeric(s, errors="coerce")
    if pd.isna(num):
        return None
    v = float(num)
    if 0.0 < abs(v) <= 1.5:
        v *= 100.0
    return round(v, 2)


def _detect_metric_tag(text) -> str | None:
    if pd.isna(text):
        return None
    s = str(text).strip().lower()
    if not s:
        return None
    if re.search(r"\bpar\b", s):
        return "PAR"
    if re.search(r"\botr\b", s):
        return "OTR"
    if re.search(r"\bcrr\b", s):
        return "CRR"
    return None


def _match_month_alias(raw_label) -> str | None:
    if pd.isna(raw_label):
        return None
    s = str(raw_label).strip().lower()
    if not s:
        return None
    if s in MONTH_ALIASES:
        return MONTH_ALIASES[s]
    m = re.search(r"\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b", s)
    if m:
        return MONTH_ALIASES.get(m.group(1))
    return None


def _is_product_header_cell(val) -> bool:
    if pd.isna(val):
        return False
    s = str(val).strip().lower()
    return any(tok in s for tok in PRODUCT_HEADER_TOKENS)


def _dedupe_matrix_prefer_nonzero(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df.copy()
    work = df.copy()
    work["_nonzero_cnt"] = work[MONTHS_12].apply(
        lambda r: int((pd.to_numeric(r, errors="coerce").fillna(0.0).abs() > 0).sum()),
        axis=1,
    )
    work = work.sort_values("_nonzero_cnt", ascending=True)
    deduped = work.drop_duplicates(subset=["Metric", "Product Name"], keep="last")
    return deduped.drop(columns=["_nonzero_cnt"]).reset_index(drop=True)


def _parse_month_input_sheet(raw_df: pd.DataFrame) -> pd.DataFrame:
    if raw_df.empty:
        return pd.DataFrame()
    df = _dedupe_columns(raw_df).copy()

    month_name = None
    for r_i in range(min(5, len(df))):
        for c_i in range(min(5, df.shape[1])):
            m_cand = _match_month_alias(df.iloc[r_i, c_i])
            if m_cand:
                month_name = m_cand
                break
        if month_name:
            break
    if not month_name:
        return pd.DataFrame()

    prod_row_idx = None
    prod_col_idx = 0
    for r_i in range(min(10, len(df))):
        for c_i in range(min(4, df.shape[1])):
            if _is_product_header_cell(df.iloc[r_i, c_i]):
                prod_row_idx = r_i
                prod_col_idx = c_i
                break
        if prod_row_idx is not None:
            break
    if prod_row_idx is None:
        return pd.DataFrame()

    ratio_cols = {}
    search_rows = [prod_row_idx]
    if prod_row_idx + 1 < len(df):
        search_rows.append(prod_row_idx + 1)

    for r_i in search_rows:
        for c_i in range(df.shape[1]):
            cell_txt = str(df.iloc[r_i, c_i] or "").strip().lower()
            if not cell_txt:
                continue
            for metric in ALL_METRICS:
                if metric.lower() in cell_txt and ("%" in cell_txt or "ratio" in cell_txt or r_i > prod_row_idx):
                    if metric not in ratio_cols:
                        ratio_cols[metric] = c_i

    if not ratio_cols:
        return pd.DataFrame()

    data_start = max(search_rows) + 1
    records = []
    for r_i in range(data_start, len(df)):
        p_val = df.iloc[r_i, prod_col_idx]
        if pd.isna(p_val):
            continue
        p_name = str(p_val).strip()
        if not p_name or p_name.lower() in {"total / overall", "total", "overall portfolio kpi"}:
            continue
        for metric, c_i in ratio_cols.items():
            num = _to_percent_number(df.iloc[r_i, c_i])
            rec = {"Metric": metric, "Product Name": p_name}
            for m in MONTHS_12:
                rec[m] = num if (m == month_name and num is not None) else 0.0
            records.append(rec)

    if not records:
        return pd.DataFrame()
    return _dedupe_matrix_prefer_nonzero(pd.DataFrame(records)[["Metric", "Product Name"] + MONTHS_12])


def _parse_dashboard_comparison_sheet(raw_df: pd.DataFrame) -> pd.DataFrame:
    if raw_df.empty:
        return pd.DataFrame()
    df = _dedupe_columns(raw_df).copy()

    header_row = None
    prod_col = 0
    for r_i in range(len(df)):
        if any(_is_product_header_cell(v) for v in df.iloc[r_i].tolist()):
            header_row = r_i
            prod_col = next((c_i for c_i, v in enumerate(df.iloc[r_i].tolist()) if _is_product_header_cell(v)), 0)
            break
    if header_row is None or header_row + 1 >= len(df):
        return pd.DataFrame()

    blocks = []
    for c_i, val in enumerate(df.iloc[header_row].tolist()):
        metric = _detect_metric_tag(val)
        if metric:
            blocks.append((c_i, metric))
    if not blocks:
        return pd.DataFrame()

    sub_row = df.iloc[header_row + 1].tolist()
    block_months = []
    for b_i, (start_c, metric) in enumerate(blocks):
        end_c = blocks[b_i + 1][0] if b_i + 1 < len(blocks) else len(sub_row)
        m_map = {}
        for c_i in range(start_c, end_c):
            m_alias = _match_month_alias(sub_row[c_i])
            if m_alias and m_alias not in m_map:
                m_map[m_alias] = c_i
        if m_map:
            block_months.append((metric, m_map))

    records = []
    for r_i in range(header_row + 2, len(df)):
        p_val = df.iloc[r_i, prod_col]
        if pd.isna(p_val):
            continue
        p_name = str(p_val).strip()
        if not p_name or p_name.lower() in {"total / overall", "total", "overall portfolio kpi"}:
            continue
        for metric, m_map in block_months:
            rec = {"Metric": metric, "Product Name": p_name}
            for m in MONTHS_12:
                if m in m_map:
                    num = _to_percent_number(df.iloc[r_i, m_map[m]])
                    rec[m] = num if num is not None else 0.0
                else:
                    rec[m] = 0.0
            records.append(rec)

    if not records:
        return pd.DataFrame()
    return _dedupe_matrix_prefer_nonzero(pd.DataFrame(records)[["Metric", "Product Name"] + MONTHS_12])


def _parse_wide_otr_par_crr_sheet(raw_df: pd.DataFrame, sheet_name: str = "") -> pd.DataFrame:
    if raw_df.empty:
        return pd.DataFrame()

    df = _dedupe_columns(raw_df).copy()
    header_rows = [
        r_idx for r_idx in range(len(df))
        if any(_is_product_header_cell(v) for v in df.iloc[r_idx].tolist())
    ]
    if not header_rows:
        return pd.DataFrame()

    fallback_metric = _detect_metric_tag(sheet_name) or "OTR"
    records = []

    for h_idx in header_rows:
        row_vals = df.iloc[h_idx].tolist()
        blocks = []
        for c_idx, val in enumerate(row_vals):
            metric = _detect_metric_tag(val)
            if metric:
                blocks.append((c_idx, metric))

        if not blocks and h_idx > 0:
            for c_idx, val in enumerate(df.iloc[h_idx - 1].tolist()):
                metric = _detect_metric_tag(val)
                if metric:
                    blocks.append((c_idx, metric))

        sub_row_idx = h_idx + 1
        if sub_row_idx >= len(df):
            continue
        sub_vals = df.iloc[sub_row_idx].tolist()

        block_month_cols = []
        for b_i, (start_c, metric) in enumerate(blocks):
            end_c = blocks[b_i + 1][0] if b_i + 1 < len(blocks) else len(sub_vals)
            col_map = {}
            for c_i in range(start_c, end_c):
                matched_m = _match_month_alias(sub_vals[c_i])
                if matched_m and matched_m not in col_map:
                    col_map[matched_m] = c_i
            if col_map:
                block_month_cols.append((metric, col_map))

        if not block_month_cols:
            col_map = {}
            for c_i, val in enumerate(sub_vals):
                matched_m = _match_month_alias(val)
                if matched_m and matched_m not in col_map:
                    col_map[matched_m] = c_i
            if col_map:
                block_month_cols.append((fallback_metric, col_map))

        prod_col_idx = next((c_i for c_i, v in enumerate(row_vals) if _is_product_header_cell(v)), 0)

        for r_i in range(sub_row_idx + 1, len(df)):
            prod_val = df.iloc[r_i, prod_col_idx] if prod_col_idx < df.shape[1] else None
            if pd.isna(prod_val):
                continue
            prod_name = str(prod_val).strip()
            if not prod_name or prod_name.lower() in {
                "product name", "overall portfolio kpi", "total / weighted avg", "total"
            }:
                continue
            if "comparison" in prod_name.lower() or "আপডেট" in prod_name:
                break

            for metric, col_map in block_month_cols:
                rec = {"Metric": metric, "Product Name": prod_name}
                has_any = False
                for m in MONTHS_12:
                    if m in col_map:
                        parsed_num = _to_percent_number(df.iloc[r_i, col_map[m]])
                        if parsed_num is not None:
                            rec[m] = parsed_num
                            has_any = True
                        else:
                            rec[m] = 0.0
                    else:
                        rec[m] = 0.0
                if has_any:
                    records.append(rec)

    if not records:
        return pd.DataFrame()
    out = pd.DataFrame(records)[["Metric", "Product Name"] + MONTHS_12]
    return _dedupe_matrix_prefer_nonzero(out)


def parse_matrix_12m_data(df: pd.DataFrame, sheet_name: str = "") -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()
    safe_df = _dedupe_columns(df)

    if {"Metric", "Product Name"}.issubset(safe_df.columns) and any(m in safe_df.columns for m in MONTHS_12):
        out = safe_df.copy()
        out["Metric"] = _as_series(out, "Metric").astype(str).str.strip().str.upper()
        for m in MONTHS_12:
            if m not in out.columns:
                out[m] = 0.0
            out[m] = _as_series(out, m).map(lambda v: _to_percent_number(v) or 0.0).round(2)
        out = out[out["Product Name"].notna() & (out["Product Name"].astype(str).str.strip() != "")]
        return _dedupe_matrix_prefer_nonzero(out[["Metric", "Product Name"] + MONTHS_12])

    input_parsed = _parse_month_input_sheet(safe_df)
    if not input_parsed.empty:
        return input_parsed

    if "dashboard" in str(sheet_name).lower():
        dash_parsed = _parse_dashboard_comparison_sheet(safe_df)
        if not dash_parsed.empty:
            return dash_parsed

    for i in range(min(15, len(safe_df))):
        row_vals = [str(x).strip() for x in safe_df.iloc[i].tolist()]
        has_prod = any(_is_product_header_cell(v) for v in row_vals)
        has_metric = any(_detect_metric_tag(v) is not None for v in row_vals)
        has_month = any(_match_month_alias(v) is not None for v in row_vals)

        if has_prod and has_metric and not has_month:
            sub = safe_df.iloc[i + 1:].copy()
            sub.columns = [
                str(x).strip() if pd.notna(x) and str(x).strip() != "" else f"Col_{j}"
                for j, x in enumerate(safe_df.iloc[i])
            ]
            sub = _dedupe_columns(sub)
            prod_col = next((c for c in sub.columns if _is_product_header_cell(c)), None)
            month_col = next((c for c in sub.columns if "month" in c.lower() or "মাস" in c.lower()), None)
            if prod_col and month_col:
                records = []
                for _, r in sub.iterrows():
                    p_name = str(r.get(prod_col, "")).strip()
                    m_name = _match_month_alias(r.get(month_col, ""))
                    if not p_name or not m_name:
                        continue
                    for metric in ALL_METRICS:
                        m_col = next((c for c in sub.columns if _detect_metric_tag(c) == metric), None)
                        if m_col:
                            parsed_num = _to_percent_number(r.get(m_col))
                            if parsed_num is not None:
                                records.append((metric, p_name, m_name, parsed_num))
                if records:
                    long_df = pd.DataFrame(records, columns=["Metric", "Product Name", "Month", "Val"])
                    piv = long_df.pivot_table(
                        index=["Metric", "Product Name"],
                        columns="Month",
                        values="Val",
                        aggfunc="last",
                        fill_value=0.0,
                    ).reset_index()
                    for m in MONTHS_12:
                        if m not in piv.columns:
                            piv[m] = 0.0
                    return _dedupe_matrix_prefer_nonzero(piv[["Metric", "Product Name"] + MONTHS_12])

        if has_prod and has_month:
            sub = safe_df.iloc[i + 1:].copy()
            sub.columns = [
                str(x).strip() if pd.notna(x) and str(x).strip() != "" else f"Col_{j}"
                for j, x in enumerate(safe_df.iloc[i])
            ]
            sub = _dedupe_columns(sub)
            prod_col = next((c for c in sub.columns if _is_product_header_cell(c)), None)
            default_metric = _detect_metric_tag(sheet_name) or "OTR"
            if prod_col:
                rename_map = {}
                for c in sub.columns:
                    mm = _match_month_alias(c)
                    if mm and mm not in rename_map.values():
                        rename_map[c] = mm
                sub = sub.rename(columns=rename_map)
                if "Metric" not in sub.columns:
                    sub["Metric"] = default_metric
                sub["Metric"] = _as_series(sub, "Metric").ffill().astype(str).str.strip().str.upper()
                sub["Product Name"] = _as_series(sub, prod_col).astype(str).str.strip()
                sub = sub[sub["Product Name"] != ""]
                for m in MONTHS_12:
                    if m not in sub.columns:
                        sub[m] = 0.0
                    sub[m] = _as_series(sub, m).map(lambda v: _to_percent_number(v) or 0.0).round(2)
                return _dedupe_matrix_prefer_nonzero(sub[["Metric", "Product Name"] + MONTHS_12])

    return _parse_wide_otr_par_crr_sheet(safe_df, sheet_name=sheet_name)


def _merge_matrix_frames_max_nonzero(frames: list[pd.DataFrame]) -> pd.DataFrame:
    valid = [f for f in frames if f is not None and not f.empty]
    if not valid:
        return pd.DataFrame(columns=["Metric", "Product Name"] + MONTHS_12)
    comb = pd.concat(valid, ignore_index=True)
    comb["Metric"] = comb["Metric"].astype(str).str.strip().str.upper()
    comb["Product Name"] = comb["Product Name"].astype(str).str.strip()
    for m in MONTHS_12:
        if m not in comb.columns:
            comb[m] = 0.0
        comb[m] = pd.to_numeric(comb[m], errors="coerce").fillna(0.0)

    def _pick_val(series: pd.Series) -> float:
        nz = series[series.abs() > 0]
        if not nz.empty:
            return round(float(nz.iloc[-1]), 2)
        return round(float(series.iloc[-1]), 2)

    agg_map = {m: _pick_val for m in MONTHS_12}
    merged = comb.groupby(["Metric", "Product Name"], as_index=False).agg(agg_map)
    return merged[["Metric", "Product Name"] + MONTHS_12]


def extract_metrics_from_excel_sheets(loaded_sheets: dict, valid_names: list) -> tuple[pd.DataFrame, list]:
    collected = []
    diag_rows = []
    ordered_names = sorted(
        [s for s in valid_names if sanitize_sheet_name(s) != "Matrix_12M_Data"],
        key=lambda s: (1 if "dashboard" in s.lower() else 0, s),
    )
    for s_name in ordered_names:
        raw_df = loaded_sheets.get(s_name)
        if raw_df is None or raw_df.empty:
            continue
        parsed = parse_matrix_12m_data(raw_df, sheet_name=s_name)
        if not parsed.empty:
            collected.append(parsed)
            diag_rows.append({
                "Sheet": s_name,
                "Rows": len(parsed),
                "Metrics": parsed["Metric"].value_counts().to_dict(),
            })
    if not collected:
        return pd.DataFrame(columns=["Metric", "Product Name"] + MONTHS_12), diag_rows
    return _merge_matrix_frames_max_nonzero(collected), diag_rows


def rebuild_matrix_from_saved_sheets(file_key: str, sheets: list) -> tuple[pd.DataFrame, list]:
    loaded_sheets = {}
    valid_names = []
    for s_name in sheets:
        if sanitize_sheet_name(s_name) == "Matrix_12M_Data":
            continue
        df = load_sheet(file_key, s_name)
        if df is not None and not df.empty:
            loaded_sheets[s_name] = df
            valid_names.append(s_name)
    return extract_metrics_from_excel_sheets(loaded_sheets, valid_names)


def merge_report_clean_on_upload(file_key: str, new_parsed_df: pd.DataFrame, file_name: str | None = None):
    if new_parsed_df.empty:
        return
    clean_sheet_key = "Clean_Monthly_Input"
    existing_df = parse_report_monthly_data(load_sheet(file_key, clean_sheet_key))
    if existing_df.empty or "Month" not in existing_df.columns:
        save_sheet(file_key, clean_sheet_key, new_parsed_df, file_name=file_name)
        return

    new_months = {
        m for m in _as_series(new_parsed_df, "Month").dropna().astype(str)
        if m.strip() and m in MONTH_RANK
    }
    if not new_months:
        new_months = set(_as_series(new_parsed_df, "Month").dropna().astype(str))

    kept_old = existing_df[~_as_series(existing_df, "Month").astype(str).isin(new_months)].copy()
    merged = pd.concat([kept_old, new_parsed_df], ignore_index=True)
    merged["_rank"] = _as_series(merged, "Month").map(lambda m: MONTH_RANK.get(str(m), 9999))
    merged = merged.sort_values("_rank").drop(columns=["_rank"]).reset_index(drop=True)
    save_sheet(file_key, clean_sheet_key, merged, file_name=file_name)


def seed_default_data_if_missing():
    conn = get_conn()
    existing = {r[0] for r in conn.execute("SELECT file_key FROM file_registry").fetchall()}
    conn.close()

    if "report_dashboard" not in existing:
        rows = []
        for m in ["25-Dec", "26-Jun", "26-Dec"]:
            for idx, br in enumerate(DEFAULT_BRANCHES):
                factor = 1.0 + (idx * 0.04) + (0.05 if m == "26-Dec" else 0.0)
                rows.append({
                    "Month": m, "Branch Name": br,
                    "Samity": round(35 * factor, 2), "Member": round(880 * factor, 2),
                    "Borrower": round(620 * factor, 2), "Disbursment": round(10500000 * factor, 2),
                    "Loan Collection": round(9200000 * factor, 2), "Outstanding": round(45000000 * factor, 2),
                    "Savings Collection": round(2100000 * factor, 2), "Savings Refund": round(950000 * factor, 2),
                    "Savings Balance": round(12600000 * factor, 2), "Due": round(1800000 * factor, 2),
                    "Total Due": round(5100000 * factor, 2), "STD": round(41000000 * factor, 2),
                    "Total Income": round(4800000 * factor, 2), "Total Expense": round(3200000 * factor, 2),
                    "Profit": round(1600000 * factor, 2), "OTR": round(94.3 - idx * 0.2, 2),
                    "PAR": round(13.8 + idx * 0.25, 2), "CRR": round(96.1 - idx * 0.15, 2),
                })
        save_sheet("report_dashboard", "Clean_Monthly_Input", pd.DataFrame(rows), file_name="Khulshi_Report_Default.xlsx")

    if "budget_dashboard" not in existing:
        parts_rows = []
        part_defs = [
            ("Portfolio & Outreach", [("Member", 5500), ("Borrower", 4000), ("Disbursment", 65000000), ("Outstanding", 280000000)]),
            ("Income & Expense", [("Total Income", 29000000), ("Total Expense", 19000000), ("Profit", 10000000)]),
        ]
        for p_name, comps in part_defs:
            for seq, (comp, base_val) in enumerate(comps, start=1):
                row = {"Part_Name": p_name, "Part_Seq": seq, "Component": comp, "Lookup_Key": f"{p_name}|{seq}"}
                row["Col_2"] = round(base_val * 0.98, 2)
                annual = 0.0
                for col_i in range(3, 15):
                    val = round(base_val * (1.0 + (col_i - 3) * 0.02), 2)
                    row[f"Col_{col_i}"] = val
                    annual += val
                row["Col_15"] = round(annual, 2)
                parts_rows.append(row)
        parts_df = pd.DataFrame(parts_rows)
        save_sheet("budget_dashboard", "Parts_Data", parts_df, file_name="Khulshi_Budget_Default.xlsx")
        save_sheet("budget_dashboard", "Budget_Achievement", parts_df.copy(), file_name="Khulshi_Budget_Default.xlsx")
        save_sheet("budget_dashboard", "Budget_Ach_AutoSync", pd.DataFrame({"auto_sync": [False]}), file_name="Khulshi_Budget_Default.xlsx")

    if "otr_par_crr" not in existing:
        rows = []
        for metric, base in [("PAR", 12.5), ("OTR", 94.5), ("CRR", 96.2)]:
            for idx, prod in enumerate(DEFAULT_PRODUCTS):
                r = {"Metric": metric, "Product Name": prod}
                for m_i, m in enumerate(MONTHS_12):
                    r[m] = round(base + (m_i * 0.15 if metric != "PAR" else -m_i * 0.1) + idx * 0.2, 2)
                rows.append(r)
        save_sheet("otr_par_crr", "Matrix_12M_Data", pd.DataFrame(rows), file_name="OTR_PAR_CRR_Default.xlsx")


def detect_file_key(file_name: str, fallback_key: str) -> str:
    name = file_name.lower()
    if "budget" in name:
        return "budget_dashboard"
    if any(k in name for k in ["otr", "par", "crr", "product"]):
        return "otr_par_crr"
    if any(k in name for k in ["report", "july", "june", "khulshi", "00"]):
        return "report_dashboard"
    return fallback_key


def save_excel_to_db(file_key: str, file_name: str, uploaded_file):
    create_snapshot(file_key, "before_excel_upload")
    prev_matrix = load_sheet(file_key, "Matrix_12M_Data") if file_key == "otr_par_crr" else pd.DataFrame()

    excel_path = os.path.join(DATA_DIR, f"{file_key}.xlsx")
    with open(excel_path, "wb") as f:
        f.write(uploaded_file.getbuffer())

    with pd.ExcelFile(excel_path, engine="openpyxl") as xls:
        sheet_names = list(xls.sheet_names)
        if not sheet_names:
            raise ValueError("আপলোড করা Excel ফাইলে কোনো শীট পাওয়া যায়নি।")

        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE ?", (f"{file_key}__%",))
        for (tbl,) in cur.fetchall():
            cur.execute(f'DROP TABLE IF EXISTS "{tbl}"')

        loaded_sheets = {}
        failed_sheets = []
        for sheet in sheet_names:
            safe_sheet = sanitize_sheet_name(sheet)
            try:
                df = pd.read_excel(xls, sheet_name=sheet, header=None)
            except Exception as exc:
                failed_sheets.append((sheet, str(exc)))
                continue
            df.columns = [f"Col_{j}" for j in range(len(df.columns))]
            df.to_sql(f"{file_key}__{safe_sheet}", conn, if_exists="replace", index=False)
            loaded_sheets[sheet] = df

        cur.execute(
            "INSERT OR REPLACE INTO file_registry (file_key, file_name, updated_at) VALUES (?, ?, CURRENT_TIMESTAMP)",
            (file_key, file_name),
        )
        conn.commit()
        conn.close()

        valid_names = [s for s in sheet_names if s in loaded_sheets]
        if not valid_names:
            raise ValueError(f"Excel ফাইলের কোনো শীট পড়া সম্ভব হয়নি। ত্রুটি: {failed_sheets}")

        def _pick_parsed(candidates, parser_fn):
            ordered = [c for c in candidates if c in valid_names] + [s for s in valid_names if s not in candidates]
            for s_cand in ordered:
                raw_df = loaded_sheets.get(s_cand)
                if raw_df is None or raw_df.empty:
                    continue
                parsed_df = parser_fn(raw_df)
                if not parsed_df.empty:
                    return parsed_df
            return pd.DataFrame()

        if file_key == "report_dashboard":
            preferred = next((s for s in valid_names if s.strip() == "ডাটা ইনপুট"), valid_names[-1])
            parsed = _pick_parsed(
                [preferred],
                lambda df: parse_report_monthly_data(df)
                if (
                    not parse_report_monthly_data(df).empty
                    and {"Month", "Branch Name"}.issubset(parse_report_monthly_data(df).columns)
                )
                else pd.DataFrame(),
            )
            if not parsed.empty:
                merge_report_clean_on_upload(file_key, parsed, file_name=file_name)

        elif file_key == "budget_dashboard":
            parsed_parts = _pick_parsed(["Parts_Data"], parse_budget_parts_data)
            if not parsed_parts.empty:
                save_sheet(file_key, "Parts_Data", parsed_parts, file_name=file_name)
                save_sheet(file_key, "Budget_Achievement", parsed_parts.copy(), file_name=file_name)
            save_sheet(file_key, "Budget_Ach_AutoSync", pd.DataFrame({"auto_sync": [False]}), file_name=file_name)

        elif file_key == "otr_par_crr":
            merged_mat, diag_rows = extract_metrics_from_excel_sheets(loaded_sheets, valid_names)
            st.session_state["otr_diag_rows"] = diag_rows
            if not merged_mat.empty:
                save_sheet(file_key, "Matrix_12M_Data", merged_mat, file_name=file_name)
                present = sorted(merged_mat["Metric"].dropna().astype(str).str.upper().unique().tolist())
                missing = [m for m in ALL_METRICS if m not in present]
                if missing:
                    st.warning(
                        f"⚠️ ফাইলে শুধু **{', '.join(present)}** পাওয়া গেছে; **{', '.join(missing)}** পাওয়া যায়নি।"
                    )
            elif not prev_matrix.empty:
                save_sheet(file_key, "Matrix_12M_Data", prev_matrix, file_name=file_name)
                st.toast("⚠️ নতুন ফাইলে ম্যাট্রিক্স পার্স করা যায়নি; আগের ডাটা রাখা হয়েছে।")

        if failed_sheets:
            st.toast(f"⚠️ {len(failed_sheets)}টি শীট স্কিপ করা হয়েছে: {', '.join(name for name, _ in failed_sheets)}")


def get_registry() -> pd.DataFrame:
    conn = get_conn()
    df = pd.read_sql("SELECT file_key, file_name, updated_at FROM file_registry", conn)
    conn.close()
    return df


def export_excel_bytes(file_key: str) -> bytes:
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        sheets = get_sheets(file_key) or ["Data"]
        for sheet in sheets:
            df = load_sheet(file_key, sheet)
            drop_cols = [c for c in ["ID", "ক্রমিক"] if c in df.columns]
            if drop_cols:
                df = df.drop(columns=drop_cols)
            df = round_df_2(df)
            df.to_excel(writer, sheet_name=sanitize_sheet_name(sheet), index=False)
    return out.getvalue()


def create_empty_month_block(month_label: str, template_cols=None) -> pd.DataFrame:
    base_cols = template_cols or (["Branch Name"] + REPORT_SUM_COLS)
    cols = [c for c in base_cols if c != "Month"]
    rows = [{**{c: (br if c == "Branch Name" else 0.0) for c in cols}, "Month": month_label} for br in DEFAULT_BRANCHES]
    return pd.DataFrame(rows)[["Month"] + cols]


def build_month_block_with_total(month_df: pd.DataFrame) -> pd.DataFrame:
    comp_cols = get_all_report_components(month_df)
    cols = list(dict.fromkeys([c for c in ["Branch Name"] + comp_cols if c in month_df.columns or c == "Branch Name"]))
    block = month_df[[c for c in cols if c in month_df.columns]].copy()
    for c in comp_cols:
        if c in block.columns:
            block[c] = clean_numeric_series(_as_series(block, c)).fillna(0.0).round(2)
    if "Branch Name" in block.columns:
        block = block[~_as_series(block, "Branch Name").apply(is_invalid_branch_row)].copy()
    if block.empty:
        block = create_empty_month_block("", cols).drop(columns=["Month"], errors="ignore")

    total_row = {"Branch Name": "Total"}
    for c in comp_cols:
        if c in block.columns:
            if norm_col(c) in RATE_METRIC_KEYS:
                total_row[c] = safe_weighted_rate(block, c)
            else:
                total_row[c] = round(float(block[c].sum()), 2)
    return round_df_2(pd.concat([block, pd.DataFrame([total_row])], ignore_index=True), exclude_cols=["Branch Name"])


def render_otr_par_crr_dashboard(selected_key: str, sheets: list, active_fname: str, editor_ok: bool):
    st.markdown(
        """
        <div class="navy-banner">
            <h2>📊 12-Month Product-Wise OTR, PAR & CRR</h2>
            <p>ম্যাট্রিক্স ভিউ, ২ মাসের তুলনা ও MoM বিশ্লেষণ</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    matrix_key = "Matrix_12M_Data"
    mat_df = parse_matrix_12m_data(load_sheet(selected_key, matrix_key), sheet_name=matrix_key)

    present_metrics_set = (
        set(_as_series(mat_df, "Metric").dropna().astype(str).str.upper())
        if not mat_df.empty and "Metric" in mat_df.columns
        else set()
    )

    if sheets and not set(ALL_METRICS).issubset(present_metrics_set):
        rebuilt_mat, rebuilt_diag = rebuild_matrix_from_saved_sheets(selected_key, sheets)
        if rebuilt_diag:
            st.session_state["otr_diag_rows"] = rebuilt_diag
        if not rebuilt_mat.empty:
            mat_df = _merge_matrix_frames_max_nonzero([mat_df, rebuilt_mat])
            save_sheet(selected_key, matrix_key, mat_df)
            present_metrics_set = set(_as_series(mat_df, "Metric").dropna().astype(str).str.upper())

    if editor_ok and st.session_state.get("otr_diag_rows"):
        with st.expander("🔍 সর্বশেষ আপলোডের পার্স ডায়াগনস্টিক"):
            st.dataframe(pd.DataFrame(st.session_state["otr_diag_rows"]), use_container_width=True, hide_index=True)

    missing_metrics = [m for m in ALL_METRICS if m not in present_metrics_set]
    if missing_metrics:
        st.info(f"নোট: ডাটাবেজে বর্তমানে **{', '.join(missing_metrics)}** মেট্রিকের সারি পাওয়া যায়নি।")

    t1, t2, t3, t4 = st.tabs([
        "📅 ১২ মাসের ম্যাট্রিক্স",
        "⚖️ যেকোনো ২ মাসের তুলনা",
        "📝 মাসভিত্তিক ডাটা এডিট",
        "📈 MoM গ্রাফ ও চার্ট",
    ])

    with t1:
        metric_sel = st.radio("মেট্রিক:", ALL_METRICS, horizontal=True, key="matrix_view_metric")
        if mat_df.empty or metric_sel not in present_metrics_set:
            st.warning(f"`{metric_sel}` মেট্রিকের কোনো ডাটা পাওয়া যায়নি।")
        else:
            sub = mat_df[_as_series(mat_df, "Metric").astype(str).str.upper() == metric_sel][["Product Name"] + MONTHS_12].copy()
            for m in MONTHS_12:
                sub[m] = pd.to_numeric(_as_series(sub, m), errors="coerce").fillna(0.0).round(2)
            st.dataframe(
                sub.style.format({m: "{:.2f}%" for m in MONTHS_12}, na_rep="0.00"),
                use_container_width=True,
                height=450,
            )

    with t2:
        c1, c2, c3 = st.columns(3)
        m_a = c1.selectbox("মাস ১", MONTHS_12, index=4, key="cmp_m1")
        m_b = c2.selectbox("মাস ২", MONTHS_12, index=5, key="cmp_m2")
        met_c = c3.selectbox("মেট্রিক", ALL_METRICS, key="cmp_met")
        if mat_df.empty or met_c not in present_metrics_set:
            st.warning(f"`{met_c}` মেট্রিকের কোনো ডাটা পাওয়া যায়নি।")
        else:
            sub = mat_df[_as_series(mat_df, "Metric").astype(str).str.upper() == met_c][["Product Name", m_a, m_b]].copy()
            v_a = pd.to_numeric(_as_series(sub, m_a), errors="coerce").fillna(0.0)
            v_b = pd.to_numeric(_as_series(sub, m_b), errors="coerce").fillna(0.0)
            sub[m_a] = v_a.round(2)
            sub[m_b] = v_b.round(2)
            sub["Difference"] = (v_b - v_a).round(2)
            st.dataframe(
                format_2dec_style(
                    sub,
                    exclude_cols=["Product Name"],
                    variance_cols=["Difference"],
                    component_col=None,
                ).map(lambda v: get_variance_style(v, met_c), subset=["Difference"]),
                use_container_width=True,
            )

    with t3:
        met_e = st.selectbox("মেট্রিক", ALL_METRICS, key="met_edit_sel")
        if mat_df.empty or met_e not in present_metrics_set:
            sub_e = pd.DataFrame({"Product Name": DEFAULT_PRODUCTS})
            for m in MONTHS_12:
                sub_e[m] = 0.0
        else:
            sub_e = mat_df[_as_series(mat_df, "Metric").astype(str).str.upper() == met_e][["Product Name"] + MONTHS_12].copy()

        for m in MONTHS_12:
            if m not in sub_e.columns:
                sub_e[m] = 0.0
            sub_e[m] = pd.to_numeric(_as_series(sub_e, m), errors="coerce").fillna(0.0).round(2)

        if not editor_ok:
            st.dataframe(sub_e.style.format({m: "{:.2f}%" for m in MONTHS_12}, na_rep="0.00"), use_container_width=True)
        else:
            edited_mat = st.data_editor(
                sub_e,
                num_rows="dynamic",
                use_container_width=True,
                hide_index=True,
                column_config=build_dynamic_column_config(sub_e, text_cols=["Product Name"]),
                key=f"mat_editor_{met_e}",
            )
            if st.button("💾 ম্যাট্রিক্স সেভ করুন", type="primary"):
                clean_ed = edited_mat.copy()
                clean_ed["Product Name"] = clean_ed["Product Name"].astype(str).str.strip()
                clean_ed = clean_ed[clean_ed["Product Name"] != ""]
                clean_ed = clean_ed[~clean_ed["Product Name"].str.lower().isin({"total", "overall portfolio kpi"})]
                if clean_ed.empty:
                    st.warning("সেভ করার মতো কোনো বৈধ প্রোডাক্ট সারি নেই।")
                else:
                    create_snapshot(selected_key, "before_matrix_save")
                    for m in MONTHS_12:
                        clean_ed[m] = pd.to_numeric(_as_series(clean_ed, m), errors="coerce").fillna(0.0).round(2)
                    clean_ed["Metric"] = met_e
                    target_cols = ["Metric", "Product Name"] + MONTHS_12
                    kept = (
                        mat_df[_as_series(mat_df, "Metric").astype(str).str.upper() != met_e][target_cols]
                        if (not mat_df.empty and "Metric" in mat_df.columns)
                        else pd.DataFrame(columns=target_cols)
                    )
                    new_mat = _merge_matrix_frames_max_nonzero([kept, clean_ed[target_cols]])
                    save_sheet(selected_key, matrix_key, new_mat)
                    st.success("ম্যাট্রিক্স সেভ হয়েছে!")
                    st.rerun()

    with t4:
        met_g = st.selectbox("মেট্রিক", ALL_METRICS, key="mom_graph_metric")
        if mat_df.empty or met_g not in present_metrics_set:
            st.warning(f"`{met_g}` মেট্রিকের কোনো ডাটা পাওয়া যায়নি।")
        else:
            sub_g = mat_df[_as_series(mat_df, "Metric").astype(str).str.upper() == met_g][["Product Name"] + MONTHS_12].copy()
            for m in MONTHS_12:
                sub_g[m] = pd.to_numeric(_as_series(sub_g, m), errors="coerce").fillna(0.0)
            series_m = sub_g[MONTHS_12].mean().round(2)
            mom_df = pd.DataFrame({
                f"{met_g} (%)": series_m,
                "MoM Change": series_m.diff().fillna(0.0).round(2),
            })
            st.line_chart(mom_df[[f"{met_g} (%)"]], height=300)
            mom_view = mom_df.reset_index().rename(columns={"index": "Month"})
            st.dataframe(
                format_2dec_style(mom_view, exclude_cols=["Month"], variance_cols=None)
                .map(lambda v: get_variance_style(v, met_g), subset=["MoM Change"]),
                use_container_width=True,
            )

    st.download_button(
        "⬇️ ম্যাট্রিক্স Excel ডাউনলোড",
        data=export_excel_bytes(selected_key),
        file_name=f"Export_{active_fname}",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ---------------- Init & Auto-Seed ----------------
init_db()
seed_default_data_if_missing()

if "active_dashboard" not in st.session_state:
    st.session_state["active_dashboard"] = "report_dashboard"
if "show_editor_login" not in st.session_state:
    st.session_state["show_editor_login"] = False

reg_df = get_registry()
uploaded_keys = reg_df["file_key"].tolist() if not reg_df.empty else []
selected_key = st.session_state["active_dashboard"]
active_fname = (
    reg_df.loc[reg_df["file_key"] == selected_key, "file_name"].iloc[0]
    if selected_key in uploaded_keys
    else f"{selected_key}.xlsx"
)
editor_ok = is_editor_authenticated()

# ---------------- Sidebar ----------------
with st.sidebar:
    st.title("📁 Khulshi Portal")

    b_col1, b_col2 = st.columns(2)
    with b_col1:
        if st.button("👁️ Viewer মোড", use_container_width=True, type="primary" if not editor_ok else "secondary"):
            st.session_state["editor_auth_ok"] = False
            st.session_state["show_editor_login"] = False
            st.rerun()
    with b_col2:
        if st.button("✏️ Editor মোড", use_container_width=True, type="primary" if editor_ok else "secondary"):
            if not editor_ok:
                st.session_state["show_editor_login"] = True
                st.rerun()

    if editor_ok:
        st.caption("বর্তমান অবস্থা: **🟢 Editor মোড**")
        st.markdown("---")
        st.subheader("📤 Excel ফাইল আপলোড")
        bulk_files = st.file_uploader("১টি বা ৩টি Excel ফাইল (.xlsx)", type=["xlsx"], accept_multiple_files=True, key="bulk_3_files")
        upload_targets = {}
        if bulk_files:
            option_keys = list(FILE_OPTIONS.keys())
            for idx, uf in enumerate(bulk_files):
                guessed = detect_file_key(uf.name, selected_key)
                upload_targets[idx] = st.selectbox(
                    f"`{uf.name}`",
                    options=option_keys,
                    index=option_keys.index(guessed),
                    format_func=lambda k: FILE_OPTIONS[k],
                    key=f"target_map_{idx}_{uf.name}",
                )
            if st.button("💾 সিলেক্ট করা ফাইল সেভ করুন", type="primary", use_container_width=True):
                for idx, uf in enumerate(bulk_files):
                    save_excel_to_db(upload_targets[idx], uf.name, uf)
                st.session_state.pop("overview_last_known_filled", None)
                st.success(f"✅ {len(bulk_files)}টি ফাইল সেভ হয়েছে!")
                st.rerun()

        with st.expander("♻️ ব্যাকআপ রিস্টোর"):
            snap_file = st.file_uploader("JSON স্ন্যাপশট আপলোড", type=["json"], key="restore_json_up")
            if snap_file and st.button("এই স্ন্যাপশট রিস্টোর করুন", key="btn_restore_json"):
                create_snapshot(selected_key, "before_json_restore")
                restore_snapshot_from_json(selected_key, snap_file.getvalue().decode("utf-8"))
                st.success("স্ন্যাপশট রিস্টোর হয়েছে!")
                st.rerun()

            conn = get_conn()
            snaps = conn.execute(
                "SELECT id, reason, created_at FROM backup_snapshots WHERE file_key = ? ORDER BY id DESC LIMIT 5",
                (selected_key,),
            ).fetchall()
            conn.close()
            for sid, reason, created_at in snaps:
                if st.button(f"↩️ #{sid} ({created_at})", key=f"rb_{sid}"):
                    conn = get_conn()
                    row = conn.execute("SELECT payload_json FROM backup_snapshots WHERE id = ?", (sid,)).fetchone()
                    conn.close()
                    if row:
                        restore_snapshot_from_json(selected_key, row[0])
                        st.success(f"স্ন্যাপশট #{sid} রিস্টোর হয়েছে!")
                        st.rerun()

        st.markdown("---")
        st.subheader("📌 ড্যাশবোর্ড স্ট্যাটাস")
        for key, label in FILE_OPTIONS.items():
            if key in uploaded_keys:
                fname = reg_df.loc[reg_df["file_key"] == key, "file_name"].iloc[0]
                st.markdown(f"✅ **{label}**\n\n`{fname}`")
            else:
                st.markdown(f"⏳ **{label}** *(ডিফল্ট)*")
    else:
        st.caption("বর্তমান অবস্থা: **👁️ Viewer মোড**")
        if st.session_state.get("show_editor_login", False):
            st.markdown("---")
            render_editor_login_form("sidebar", "Editor মোড")

    st.markdown("---")
    st.download_button(
        "⬇️ Excel রিপোর্ট ডাউনলোড",
        data=export_excel_bytes(selected_key),
        file_name=f"Report_{active_fname}",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    if editor_ok:
        st.download_button(
            "🛡️ JSON স্ন্যাপশট ডাউনলোড",
            data=export_snapshot_json_bytes(selected_key),
            file_name=f"Snapshot_{selected_key}.json",
            mime="application/json",
            use_container_width=True,
        )

# ---------------- Main Header ----------------
col_title, col_dd = st.columns([6, 4], vertical_alignment="center")
with col_title:
    st.markdown(
        """
        <div class="portal-bar">
            <p class="portal-title">📊 Khulshi Region Portal</p>
            <p class="portal-sub">সবাই সহজে ডাটা দেখতে পারবেন; আপলোড ও এডিট শুধু Editor-এর জন্য সুরক্ষিত</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
with col_dd:
    selected_key = st.selectbox(
        "ড্যাশবোর্ড নির্বাচন করুন:",
        options=list(FILE_OPTIONS.keys()),
        index=list(FILE_OPTIONS.keys()).index(st.session_state["active_dashboard"]),
        format_func=lambda k: FILE_OPTIONS[k],
        key="body_dashboard_dropdown",
    )
    st.session_state["active_dashboard"] = selected_key

sheets = get_sheets(selected_key)

# ---------------- 1. Report Dashboard ----------------
if selected_key == "report_dashboard":
    st.markdown(
        """
        <div class="navy-banner">
            <h2>📊 খুলশী রিজিওনাল | পারফরম্যান্স ড্যাশবোর্ড</h2>
            <p>মাসিক ও ব্রাঞ্চ-ভিত্তিক বিশ্লেষণ (২৫-Jan থেকে ২৯-Dec)</p>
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

    clean_sheet_key = "Clean_Monthly_Input"
    clean_df = parse_report_monthly_data(load_sheet(selected_key, clean_sheet_key))
    if clean_df.empty and sheets:
        for s_name in sheets:
            if s_name == clean_sheet_key:
                continue
            cand = parse_report_monthly_data(load_sheet(selected_key, s_name))
            if not cand.empty and "Month" in cand.columns and "Branch Name" in cand.columns:
                clean_df = cand
                save_sheet(selected_key, clean_sheet_key, clean_df)
                break

    months_ordered = sort_months_by_sequence(clean_df["Month"].tolist()) if (not clean_df.empty and "Month" in clean_df.columns) else []
    all_components = get_all_report_components(clean_df)

    with t1:
        st.caption("OTR, PAR ও CRR সম্ভব হলে Outstanding-weighted average হিসেবে গণনা করা হয়েছে।")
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

            sel_month = st.selectbox("মাস নির্বাচন করুন", options=months_ordered, index=months_ordered.index(current_sel), key="overview_month_selectbox")
            st.session_state[state_key] = sel_month

            mdf = clean_df[
                (_as_series(clean_df, "Month").astype(str) == sel_month)
                & (~_as_series(clean_df, "Branch Name").apply(is_invalid_branch_row))
            ].copy()
            for col in all_components + ["OTR", "PAR", "CRR"]:
                if col in mdf.columns:
                    mdf[col] = clean_numeric_series(_as_series(mdf, col)).fillna(0)

            def _get_sum(col_name: str) -> float:
                return round(float(mdf[col_name].sum()), 2) if col_name in mdf.columns else 0.0

            kpi_items = []
            # ১. প্রধান ও সবগুলো কম্পোনেন্ট কার্ড
            label_map = {
                "samity": ("সমিতি (SAMITY)", "border-blue"),
                "member": ("মোট সদস্য (MEMBER)", "border-blue"),
                "borrower": ("মোট ঋণী (BORROWER)", "border-teal"),
                "disbursment": ("মোট বিতরণ (DISBURSEMENT)", "border-indigo"),
                "disbursement": ("মোট বিতরণ (DISBURSEMENT)", "border-indigo"),
                "loan collection": ("ঋণ আদায় (LOAN COLLECTION)", "border-green"),
                "outstanding": ("মোট ঋণ স্থিতি (OUTSTANDING)", "border-indigo"),
                "savings collection": ("সঞ্চয় আদায় (SAVINGS COLL.)", "border-teal"),
                "savings refund": ("সঞ্চয় ফেরত (SAVINGS REFUND)", "border-amber"),
                "savings balance": ("মোট সঞ্চয় স্থিতি (SAVINGS)", "border-green"),
                "due": ("নতুন বকেয়া (DUE)", "border-amber"),
                "total due": ("মোট বকেয়া (TOTAL DUE)", "border-red"),
                "std": ("এসটিডি (STD)", "border-blue"),
                "total income": ("মোট আয় (TOTAL INCOME)", "border-green"),
                "total expense": ("মোট ব্যয় (TOTAL EXPENSE)", "border-red"),
                "profit": ("লাভ/উদ্বৃত্ত (PROFIT)", "border-green"),
                "otr": ("OTR", "border-green"),
                "par": ("PAR", "border-red"),
                "crr": ("CRR", "border-teal"),
            }
            border_cycle = ["border-blue", "border-teal", "border-indigo", "border-green", "border-amber", "border-red"]

            display_cols = list(all_components)
            for extra_rate in ("OTR", "PAR", "CRR"):
                if extra_rate in mdf.columns and extra_rate not in display_cols:
                    display_cols.append(extra_rate)

            for idx, col in enumerate(display_cols):
                key = norm_col(col)
                title, b_cls = label_map.get(key, (col.upper(), border_cycle[idx % len(border_cycle)]))
                if key in RATE_METRIC_KEYS:
                    val_str = f"{safe_weighted_rate(mdf, col):.2f}%"
                else:
                    val_str = f"{_get_sum(col):,.2f}"
                kpi_items.append((title, val_str, f"মাস: {sel_month}", b_cls))

            for start_i in range(0, len(kpi_items), 4):
                row_chunk = kpi_items[start_i:start_i + 4]
                cols_ui = st.columns(4)
                for col_ui, (t_str, v_str, s_str, b_cls) in zip(cols_ui, row_chunk):
                    with col_ui:
                        kpi_card(t_str, v_str, s_str, b_cls)
        else:
            st.warning("আপলোড করা ফাইলে মাসিক `Month` / `Branch Name` কাঠামো মেলেনি।")

    with t2:
        if len(months_ordered) >= 2:
            branches_avail = []
            if not clean_df.empty and "Branch Name" in clean_df.columns:
                branches_avail = sorted([
                    str(b).strip()
                    for b in _as_series(clean_df, "Branch Name").dropna().unique()
                    if not is_invalid_branch_row(b)
                ])
            scope_options = ["সম্পূর্ণ অঞ্চল (All Branches)"] + [f"শাখা: {b}" for b in branches_avail]

            c1, c2, c3 = st.columns([2, 2, 2])
            scope_sel = c1.selectbox("অঞ্চল / শাখা", scope_options, index=0, key="cmp_scope_sel")
            m_base = c2.selectbox("Base Month", months_ordered, index=0, key="rep_cmp_base")
            m_comp = c3.selectbox("Compare Month", months_ordered, index=len(months_ordered) - 1, key="rep_cmp_comp")

            base_sub = clean_df[
                (_as_series(clean_df, "Month").astype(str) == m_base)
                & (~_as_series(clean_df, "Branch Name").apply(is_invalid_branch_row))
            ]
            comp_sub = clean_df[
                (_as_series(clean_df, "Month").astype(str) == m_comp)
                & (~_as_series(clean_df, "Branch Name").apply(is_invalid_branch_row))
            ]

            if scope_sel.startswith("শাখা: "):
                target_branch = scope_sel.replace("শাখা: ", "", 1)
                base_sub = base_sub[_as_series(base_sub, "Branch Name").astype(str).str.strip() == target_branch]
                comp_sub = comp_sub[_as_series(comp_sub, "Branch Name").astype(str).str.strip() == target_branch]

            compare_cols = list(all_components)
            for extra_rate in ("OTR", "PAR", "CRR"):
                if extra_rate in clean_df.columns and extra_rate not in compare_cols:
                    compare_cols.append(extra_rate)

            rows = []
            for col in compare_cols:
                is_rate = norm_col(col) in RATE_METRIC_KEYS
                if is_rate:
                    v1 = safe_weighted_rate(base_sub, col)
                    v2 = safe_weighted_rate(comp_sub, col)
                else:
                    v1 = (
                        round(float(clean_numeric_series(_as_series(base_sub, col)).fillna(0.0).sum()), 2)
                        if col in base_sub.columns else 0.0
                    )
                    v2 = (
                        round(float(clean_numeric_series(_as_series(comp_sub, col)).fillna(0.0).sum()), 2)
                        if col in comp_sub.columns else 0.0
                    )
                diff = round(v2 - v1, 2)
                pct = round((diff / abs(v1) * 100), 2) if v1 else 0.0
                rows.append({"Component": col, m_base: v1, m_comp: v2, "Variance": diff, "Growth %": pct})
            st.dataframe(
                format_2dec_style(pd.DataFrame(rows), exclude_cols=["Component"], variance_cols=["Variance", "Growth %"]),
                use_container_width=True,
            )
        else:
            st.info("তুলনার জন্য অন্তত ২টি মাসের ডাটা প্রয়োজন।")

    with t3:
        if months_ordered and all_components:
            metric = st.selectbox("ট্রেন্ড দেখার সূচক", all_components)
            tdf = clean_df[~_as_series(clean_df, "Branch Name").apply(is_invalid_branch_row)].copy()
            tdf[metric] = clean_numeric_series(_as_series(tdf, metric)).fillna(0.0).round(2)
            if norm_col(metric) in RATE_METRIC_KEYS:
                grp_vals = {
                    m: safe_weighted_rate(tdf[_as_series(tdf, "Month").astype(str) == m], metric)
                    for m in months_ordered
                }
                grp = pd.Series(grp_vals)
            else:
                grp = tdf.groupby("Month", sort=False)[metric].sum().reindex(months_ordered).dropna().round(2)
            st.line_chart(grp)
        else:
            st.info("ট্রেন্ড চার্ট দেখানোর মতো ডাটা নেই।")

    with t4:
        if not clean_df.empty and "Branch Name" in clean_df.columns:
            branches = [b for b in _as_series(clean_df, "Branch Name").dropna().unique() if not is_invalid_branch_row(b)]
            if branches:
                sel_br = st.selectbox("ব্রাঞ্চ নির্বাচন করুন", branches)
                br_df = clean_df[_as_series(clean_df, "Branch Name") == sel_br].copy()
                br_df["_rank"] = _as_series(br_df, "Month").map(lambda m: MONTH_RANK.get(str(m), 9999))
                br_df = br_df.sort_values("_rank").drop(columns=["_rank"])
                st.dataframe(format_2dec_style(br_df, exclude_cols=["Month", "Branch Name"]), use_container_width=True)
        else:
            st.info("ব্রাঞ্চ ডাটা পাওয়া যায়নি।")

    with t5:
        if not months_ordered:
            st.info("কোনো মাসিক ডাটা নেই।")
        elif not editor_ok:
            sel_m_view = st.selectbox("দেখার মাস", months_ordered, index=len(months_ordered) - 1, key="report_view_month")
            m_df = clean_df[_as_series(clean_df, "Month").astype(str) == sel_m_view].copy()
            st.dataframe(format_2dec_style(build_month_block_with_total(m_df), exclude_cols=["Branch Name"]), use_container_width=True)
        else:
            next_month = get_next_month_in_sequence(months_ordered)
            if st.button(f"➕ Add Table ({next_month})", type="primary"):
                create_snapshot(selected_key, f"before_add_{next_month}")
                template_cols = list(clean_df.columns) if not clean_df.empty else (["Month", "Branch Name"] + REPORT_SUM_COLS)
                new_block = create_empty_month_block(next_month, template_cols)
                combined = pd.concat([clean_df, new_block], ignore_index=True) if not clean_df.empty else new_block
                combined["_rank"] = _as_series(combined, "Month").map(lambda m: MONTH_RANK.get(str(m), 9999))
                combined = combined.sort_values("_rank").drop(columns=["_rank"]).reset_index(drop=True)
                save_sheet(selected_key, clean_sheet_key, combined)
                st.rerun()

            filter_mode = st.radio("দেখার ধরন:", ["নির্দিষ্ট ১টি মাস এডিট", "সব মাস (ব্লক আকারে)"], horizontal=True)
            target_months = [st.selectbox("এডিট করার মাস", months_ordered, index=len(months_ordered) - 1)] if filter_mode == "নির্দিষ্ট ১টি মাস এডিট" else months_ordered
            updated_blocks = []
            mode_tag = "single" if filter_mode == "নির্দিষ্ট ১টি মাস এডিট" else "all"
            for m in target_months:
                m_df = clean_df[_as_series(clean_df, "Month").astype(str) == m].copy()
                block_view = round_df_2(build_month_block_with_total(m_df), exclude_cols=["Branch Name"])
                st.markdown(f"### {m}")
                edited_block = st.data_editor(
                    block_view,
                    num_rows="dynamic",
                    use_container_width=True,
                    hide_index=True,
                    column_config=build_dynamic_column_config(block_view, text_cols=["Branch Name"]),
                    key=f"block_editor_{mode_tag}_{m}",
                )
                invalid_mask = _as_series(edited_block, "Branch Name").apply(is_invalid_branch_row)
                branch_only = round_df_2(edited_block[~invalid_mask].copy(), exclude_cols=["Branch Name"])
                branch_only.insert(0, "Month", m)
                updated_blocks.append(branch_only)

            if st.button("💾 পরিবর্তন সেভ করুন", type="primary"):
                create_snapshot(selected_key, "before_report_save")
                edited_map = {str(df_b["Month"].iloc[0]): df_b for df_b in updated_blocks if not df_b.empty}
                final_parts = []
                for m in sort_months_by_sequence(list(set(months_ordered) | set(edited_map.keys()))):
                    if m in edited_map:
                        final_parts.append(edited_map[m])
                    else:
                        prev = clean_df[_as_series(clean_df, "Month").astype(str) == m].copy()
                        final_parts.append(prev[~_as_series(prev, "Branch Name").apply(is_invalid_branch_row)])
                save_sheet(selected_key, clean_sheet_key, pd.concat(final_parts, ignore_index=True))
                st.session_state.pop("overview_last_known_filled", None)
                st.success("স্ন্যাপশটসহ ডাটা সেভ হয়েছে!")
                st.rerun()

# ---------------- 2. Budget Dashboard ----------------
elif selected_key == "budget_dashboard":
    st.markdown(
        """
        <div class="navy-banner">
            <h2>💰 খুলশী বাজেট ড্যাশবোর্ড (অর্থবছর ২০২৬–২৭)</h2>
            <p>পূর্বের স্থিতি (জুন ’২৬) আলাদা রেফারেন্স • মূল বাজেট: জুলাই ’২৬ থেকে জুন ’২৭</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    parts_df = parse_budget_parts_data(load_sheet(selected_key, "Parts_Data"))
    if parts_df.empty and sheets:
        for s_name in sheets:
            cand = parse_budget_parts_data(load_sheet(selected_key, s_name))
            if not cand.empty:
                parts_df = cand
                break

    if parts_df.empty:
        st.warning("বাজেট ফাইলে `Part_Name` ও `Component` কাঠামো পাওয়া যায়নি।")
    else:
        t1, t2, t3, t_june_cmp, t4, t_chart, t5 = st.tabs([
            "✏️ টার্গেট এডিট",
            "🎯 অর্জন এডিট",
            "📋 তুলনা ও ভ্যারিয়েন্স",
            "📅 জুন ’২৬ vs জুন ’২৭ স্থিতি",
            "📦 সব পার্ট সারসংক্ষেপ",
            "📈 গ্রাফ ও MoM চার্ট",
            "💾 এক্সপোর্ট",
        ])
        part_names = _as_series(parts_df, "Part_Name").dropna().unique().tolist()
        sel_part = st.selectbox("পার্ট নির্বাচন করুন", part_names)
        ach_key = "Budget_Achievement"
        auto_sync_key = "Budget_Ach_AutoSync"

        def is_auto_sync_enabled() -> bool:
            cfg = load_sheet(selected_key, auto_sync_key)
            return False if cfg.empty or "auto_sync" not in cfg.columns else bool(cfg["auto_sync"].iloc[0])

        def get_clean_part_view(df: pd.DataFrame, part_name: str) -> pd.DataFrame:
            if df.empty:
                return pd.DataFrame()
            sub = df[_as_series(df, "Part_Name") == part_name].copy() if (part_name and "Part_Name" in df.columns) else df.copy()
            keep_cols = [c for c in ["Part_Seq", "Component"] + [col for col in df.columns if col.startswith("Col_")] if c in sub.columns and c not in HIDDEN_BUDGET_COLS]
            view = sub[keep_cols].reset_index(drop=True).rename(columns=BUDGET_MONTH_MAP)
            for col in view.columns:
                if col not in {"Part_Seq", "Component"}:
                    view[col] = clean_numeric_series(_as_series(view, col)).fillna(0.0).round(2)
            return view

        def merge_part_edit_safely(base_df: pd.DataFrame, part_name: str, edited_part_df: pd.DataFrame) -> pd.DataFrame:
            if base_df.empty or not part_name or "Part_Name" not in base_df.columns:
                return edited_part_df.rename(columns=REVERSE_MONTH_MAP).copy()
            ed_internal = edited_part_df.rename(columns=REVERSE_MONTH_MAP).copy().reset_index(drop=True)
            budget_cols_present = [f"Col_{i}" for i in range(3, 15) if f"Col_{i}" in ed_internal.columns]
            if "Col_15" in base_df.columns and budget_cols_present:
                ed_internal["Col_15"] = ed_internal[budget_cols_present].apply(clean_numeric_series).fillna(0.0).sum(axis=1).round(2)
            orig_part_rows = base_df[_as_series(base_df, "Part_Name") == part_name].copy().reset_index(drop=True)
            other_rows = base_df[_as_series(base_df, "Part_Name") != part_name].copy()
            rebuilt_rows = []
            for i, ed_row in ed_internal.iterrows():
                row_dict = {col: orig_part_rows.loc[i, col] for col in base_df.columns} if i < len(orig_part_rows) else {col: None for col in base_df.columns}
                row_dict["Part_Name"] = part_name
                for col in ed_internal.columns:
                    if col not in HIDDEN_BUDGET_COLS and col in base_df.columns:
                        row_dict[col] = ed_row[col]
                rebuilt_rows.append(row_dict)
            return pd.concat([other_rows, pd.DataFrame(rebuilt_rows)], ignore_index=True)

        def build_month_status_comparison(source_df: pd.DataFrame, base_label: str, target_label: str, part_name: str | None = None) -> pd.DataFrame:
            if source_df.empty:
                return pd.DataFrame()
            if part_name:
                sub = get_clean_part_view(source_df, part_name)
                part_series = pd.Series([part_name] * len(sub))
            else:
                sub = source_df.copy()
                keep_cols = [c for c in ["Part_Seq", "Component"] + [col for col in source_df.columns if col.startswith("Col_")] if c in sub.columns and c not in HIDDEN_BUDGET_COLS]
                part_series = _as_series(sub, "Part_Name").astype(str) if "Part_Name" in sub.columns else pd.Series([""] * len(sub))
                sub = sub[keep_cols].reset_index(drop=True).rename(columns=BUDGET_MONTH_MAP)
            if sub.empty or base_label not in sub.columns or target_label not in sub.columns:
                return pd.DataFrame()
            rows = []
            for i in range(len(sub)):
                comp = str(sub.loc[i, "Component"]) if "Component" in sub.columns else f"Row_{i + 1}"
                v_base = float(pd.to_numeric(sub.loc[i, base_label], errors="coerce") or 0.0)
                v_target = float(pd.to_numeric(sub.loc[i, target_label], errors="coerce") or 0.0)
                diff = round(v_target - v_base, 2)
                growth_pct = round((diff / abs(v_base)) * 100.0, 2) if v_base != 0 else 0.0
                row = {
                    "Component": comp,
                    f"বেজ মান্থ: {base_label}": round(v_base, 2),
                    f"টার্গেট মান্থ: {target_label}": round(v_target, 2),
                    f"পার্থক্য ({target_label} - {base_label})": diff,
                    "গ্রোথ %": growth_pct,
                }
                if not part_name:
                    row = {"Part_Name": str(part_series.iloc[i]), **row}
                rows.append(row)
            return pd.DataFrame(rows)

        def style_month_comparison(df: pd.DataFrame, base_col: str, target_col: str, diff_col: str):
            styler = format_2dec_style(df, exclude_cols=["Part_Name", "Component"], variance_cols=[diff_col, "গ্রোথ %"])
            if base_col in df.columns and target_col in df.columns:
                t_idx = list(df.columns).index(target_col)
                def _highlight_target(row):
                    styles = [""] * len(row)
                    try:
                        b_val, t_val = float(row[base_col]), float(row[target_col])
                        comp_name = row.get("Component", "")
                        styles[t_idx] = get_variance_style(t_val - b_val, comp_name)
                    except Exception:
                        pass
                    return styles
                styler = styler.apply(_highlight_target, axis=1)
            return styler

        ach_df = parse_budget_parts_data(load_sheet(selected_key, ach_key))
        if ach_df.empty:
            ach_df = parts_df.copy()

        with t1:
            tbl = get_clean_part_view(parts_df, sel_part)
            if not editor_ok:
                st.dataframe(format_2dec_style(tbl, exclude_cols=["Part_Seq", "Component"]), use_container_width=True)
            else:
                auto_sync = st.checkbox("টার্গেট সেভ করলে অর্জনও সিঙ্ক হবে", value=is_auto_sync_enabled(), key="budget_auto_sync_cb")
                ed_target = st.data_editor(tbl, use_container_width=True, hide_index=True, column_config=build_dynamic_column_config(tbl, text_cols=["Component"]), key=f"budget_target_ed_{sel_part}")
                if st.button("💾 টার্গেট সেভ করুন", type="primary"):
                    create_snapshot(selected_key, "before_budget_target_save")
                    save_sheet(selected_key, "Parts_Data", merge_part_edit_safely(parts_df, sel_part, ed_target))
                    save_sheet(selected_key, auto_sync_key, pd.DataFrame({"auto_sync": [bool(auto_sync)]}))
                    if auto_sync:
                        save_sheet(selected_key, ach_key, merge_part_edit_safely(ach_df, sel_part, ed_target))
                    st.success("টার্গেট ও বার্ষিক মোট সেভ হয়েছে!")
                    st.rerun()

        with t2:
            tbl_ach = get_clean_part_view(ach_df, sel_part)
            if not editor_ok:
                st.dataframe(format_2dec_style(tbl_ach, exclude_cols=["Part_Seq", "Component"]), use_container_width=True)
            else:
                ed_ach = st.data_editor(tbl_ach, use_container_width=True, hide_index=True, column_config=build_dynamic_column_config(tbl_ach, text_cols=["Component"]), key=f"budget_ach_ed_{sel_part}")
                if st.button("💾 অর্জন সেভ করুন", type="primary"):
                    create_snapshot(selected_key, "before_budget_ach_save")
                    save_sheet(selected_key, ach_key, merge_part_edit_safely(ach_df, sel_part, ed_ach))
                    save_sheet(selected_key, auto_sync_key, pd.DataFrame({"auto_sync": [False]}))
                    st.success("অর্জন ও বার্ষিক মোট সেভ হয়েছে!")
                    st.rerun()

        with t3:
            t_sub, a_sub = get_clean_part_view(parts_df, sel_part), get_clean_part_view(ach_df, sel_part)
            all_val_cols = [c for c in BUDGET_MONTH_MAP.values() if c in t_sub.columns]
            budget_var_cols = [c for c in all_val_cols if c != OPENING_BUDGET_LABEL]
            base_cols = [c for c in ["Part_Seq", "Component"] if c in t_sub.columns]
            var_df = t_sub[base_cols].copy()
            for c in all_val_cols:
                tv = pd.to_numeric(_as_series(t_sub, c), errors="coerce").fillna(0.0)
                av = pd.to_numeric(_as_series(a_sub, c), errors="coerce").fillna(0.0) if c in a_sub.columns else tv
                var_df[c] = (av - tv).round(2)
            st.dataframe(format_2dec_style(var_df, exclude_cols=base_cols, variance_cols=budget_var_cols), use_container_width=True)

        with t_june_cmp:
            basis = st.radio("তুলনার ভিত্তি:", ["অর্জন (Achievement)", "টার্গেট (Budget)"], horizontal=True, key="june_cmp_basis")
            base_df = ach_df if basis.startswith("অর্জন") else parts_df
            sample_view = get_clean_part_view(base_df, sel_part)
            available_labels = [lbl for lbl in BUDGET_MONTH_MAP.values() if lbl in sample_view.columns and lbl != ANNUAL_BUDGET_LABEL]
            if available_labels:
                default_base = OPENING_BUDGET_LABEL if OPENING_BUDGET_LABEL in available_labels else available_labels[0]
                default_target = BUDGET_MONTH_MAP["Col_14"] if BUDGET_MONTH_MAP["Col_14"] in available_labels else available_labels[-1]
                c_m1, c_m2 = st.columns(2)
                base_label = c_m1.selectbox("বেজ মান্থ (Base Month)", available_labels, index=available_labels.index(default_base), key="cmp_base_month")
                target_label = c_m2.selectbox("টার্গেট মান্থ (Target Month)", available_labels, index=available_labels.index(default_target), key="cmp_target_month")
                cmp_df = build_month_status_comparison(base_df, base_label, target_label, part_name=sel_part)
                if not cmp_df.empty:
                    st.dataframe(
                        style_month_comparison(cmp_df, f"বেজ মান্থ: {base_label}", f"টার্গেট মান্থ: {target_label}", f"পার্থক্য ({target_label} - {base_label})"),
                        use_container_width=True,
                        hide_index=True,
                    )

        with t4:
            num_cols = [c for c in parts_df.columns if c.startswith("Col_")]
            tmp = parts_df.copy()
            for c in num_cols:
                tmp[c] = clean_numeric_series(_as_series(tmp, c)).fillna(0.0)
            st.dataframe(format_2dec_style(tmp.groupby("Part_Name", sort=False)[num_cols].sum().round(2).rename(columns=BUDGET_MONTH_MAP)), use_container_width=True)

        with t_chart:
            t_sub, a_sub = get_clean_part_view(parts_df, sel_part), get_clean_part_view(ach_df, sel_part)
            budget_only_cols = [c for c in BUDGET_MONTH_MAP.values() if c in t_sub.columns and c not in {OPENING_BUDGET_LABEL, ANNUAL_BUDGET_LABEL}]
            if budget_only_cols and not t_sub.empty:
                target_s = t_sub[budget_only_cols].apply(pd.to_numeric, errors="coerce").fillna(0.0).sum().round(2)
                ach_s = a_sub[budget_only_cols].apply(pd.to_numeric, errors="coerce").fillna(0.0).sum().round(2)
                chart_df = pd.DataFrame({"Target": target_s, "Achievement": ach_s, "Variance": (ach_s - target_s).round(2), "MoM Change": ach_s.diff().fillna(0.0).round(2)})
                st.line_chart(chart_df[["Target", "Achievement"]], height=320)
                st.dataframe(format_2dec_style(chart_df.reset_index().rename(columns={"index": "মাস"}), exclude_cols=["মাস"], variance_cols=["Variance", "MoM Change"]), use_container_width=True)

        with t5:
            st.download_button("⬇️ বাজেট Excel ডাউনলোড", data=export_excel_bytes(selected_key), file_name=f"Export_{active_fname}", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ---------------- 3. Product-Wise OTR, PAR & CRR Dashboard ----------------
elif selected_key == "otr_par_crr":
    render_otr_par_crr_dashboard(selected_key, sheets, active_fname, editor_ok)
