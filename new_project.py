import streamlit as st
import pandas as pd
import sqlite3
import os
import io

# পেজ কনফিগারেশন
st.set_page_config(
    page_title="Khulshi Region Unified Dashboard",
    page_icon="📊",
    layout="wide"
)

# ডাটা সেভ রাখার ডিরেক্টরি ও SQLite ডাটাবেজ সেটআপ
DATA_DIR = "saved_data"
DB_PATH = os.path.join(DATA_DIR, "khulshi_unified.db")
os.makedirs(DATA_DIR, exist_ok=True)

def get_db_connection():
    return sqlite3.connect(DB_PATH, check_same_thread=False)

def init_db():
    conn = get_db_connection()
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS file_registry (
            file_key TEXT PRIMARY KEY,
            file_name TEXT,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()
    conn.close()

init_db()

# Excel ফাইল থেকে সব শিট ডাটাবেজে সেভ করা
def save_excel_to_db(file_key, file_name, uploaded_file):
    excel_path = os.path.join(DATA_DIR, f"{file_key}.xlsx")
    with open(excel_path, "wb") as f:
        f.write(uploaded_file.getbuffer())
    
    xls = pd.ExcelFile(excel_path)
    conn = get_db_connection()
    
    # আগে থাকা টেবিলগুলো ক্লিন করা
    c = conn.cursor()
    c.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE ?", (f"{file_key}__%",))
    for row in c.fetchall():
        c.execute(f'DROP TABLE IF EXISTS "{row[0]}"')
    
    for sheet in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=sheet)
        # কলাম নাম স্ট্রিং ও ইউনিক করা
        df.columns = [str(col) for col in df.columns]
        table_name = f"{file_key}__{sheet}"
        df.to_sql(table_name, conn, if_exists="replace", index=False)
    
    c.execute("""
        INSERT OR REPLACE INTO file_registry (file_key, file_name, updated_at)
        VALUES (?, ?, CURRENT_TIMESTAMP)
    """, (file_key, file_name))
    conn.commit()
    conn.close()

# ডাটাবেজ থেকে নির্দিষ্ট শিট লোড করা
def load_sheet_from_db(file_key, sheet_name):
    conn = get_db_connection()
    table_name = f"{file_key}__{sheet_name}"
    try:
        df = pd.read_sql(f'SELECT * FROM "{table_name}"', conn)
    except Exception:
        df = pd.DataFrame()
    conn.close()
    return df

# এডিট করা ডাটা ডাটাবেজ ও Excel ফাইলে সেভ করা
def update_sheet_in_db(file_key, sheet_name, df):
    conn = get_db_connection()
    table_name = f"{file_key}__{sheet_name}"
    df.to_sql(table_name, conn, if_exists="replace", index=False)
    conn.execute("UPDATE file_registry SET updated_at = CURRENT_TIMESTAMP WHERE file_key = ?", (file_key,))
    conn.commit()
    conn.close()

def get_sheets_for_file(file_key):
    conn = get_db_connection()
    c = conn.cursor()
    c.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE ?", (f"{file_key}__%",))
    sheets = [row[0].split("__", 1)[1] for row in c.fetchall()]
    conn.close()
    return sheets

def get_uploaded_files():
    conn = get_db_connection()
    df = pd.read_sql("SELECT file_key, file_name, updated_at FROM file_registry", conn)
    conn.close()
    return df

def delete_file_from_db(file_key):
    conn = get_db_connection()
    c = conn.cursor()
    c.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE ?", (f"{file_key}__%",))
    for row in c.fetchall():
        c.execute(f'DROP TABLE IF EXISTS "{row[0]}"')
    c.execute("DELETE FROM file_registry WHERE file_key = ?", (file_key,))
    conn.commit()
    conn.close()
    excel_path = os.path.join(DATA_DIR, f"{file_key}.xlsx")
    if os.path.exists(excel_path):
        os.remove(excel_path)

# ডাউনলোডের জন্য সব শিট নিয়ে নতুন Excel ফাইল তৈরি
def export_file_to_excel_bytes(file_key):
    sheets = get_sheets_for_file(file_key)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for s in sheets:
            df = load_sheet_from_db(file_key, s)
            df.to_excel(writer, sheet_name=s[:31], index=False)
    return output.getvalue()

# --- সাইডবার মেনু ---
st.sidebar.title("📊 Khulshi Region Portal")

FILE_OPTIONS = {
    "report_dashboard": "1. Khulshi Region July26-June27 Report Dashboard",
    "budget_dashboard": "2. Khulshi Budget Dashboard",
    "otr_par_crr": "3. Product Wise OTR, PAR & CRR Dashboard"
}

selected_key = st.sidebar.selectbox(
    "ড্যাশবোর্ড নির্বাচন করুন (Dropdown):",
    options=list(FILE_OPTIONS.keys()),
    format_func=lambda x: FILE_OPTIONS[x]
)

st.sidebar.markdown("---")
st.sidebar.subheader("📁 ফাইল আপলোড ও ম্যানেজমেন্ট")

# আপলোড করা ফাইল দেখানো
registry_df = get_uploaded_files()
uploaded_keys = registry_df['file_key'].tolist() if not registry_df.empty else []

# ফাইল আপলোড সেকশন
if selected_key not in uploaded_keys:
    st.warning(f"⚠️ '{FILE_OPTIONS[selected_key]}' এখনো আপলোড করা হয়নি। নিচ থেকে ফাইলটি আপলোড করুন।")
    up_file = st.file_uploader(f"{FILE_OPTIONS[selected_key]} আপলোড করুন (.xlsx)", type=["xlsx"], key=f"up_{selected_key}")
    if up_file:
        if st.button("💾 ফাইলটি স্থায়ীভাবে সেভ করুন", type="primary"):
            save_excel_to_db(selected_key, up_file.name, up_file)
            st.success("✅ ফাইল সফলভাবে সেভ হয়েছে! পেজ রিলোড হচ্ছে...")
            st.rerun()
else:
    file_info = registry_df[registry_df['file_key'] == selected_key].iloc[0]
    st.sidebar.success(f"সক্রিয় ফাইল: **{file_info['file_name']}**\n\nসর্বশেষ আপডেট: {file_info['updated_at']}")
    
    # ডাউনলোড বাটন
    excel_bytes = export_file_to_excel_bytes(selected_key)
    st.sidebar.download_button(
        label="⬇️ আপডেট করা Excel ডাউনলোড",
        data=excel_bytes,
        file_name=f"Updated_{file_info['file_name']}",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    
    # ডিলিট বাটন
    with st.sidebar.expander("🗑️ ফাইল ডিলিট / রিপ্লেস করুন"):
        if st.button("এই ফাইলটি ডাটাবেজ থেকে ডিলিট করুন", type="secondary"):
            delete_file_from_db(selected_key)
            st.rerun()

# --- মূল ড্যাশবোর্ড প্রদর্শন ---
if selected_key in uploaded_keys:
    st.title(FILE_OPTIONS[selected_key])
    sheets = get_sheets_for_file(selected_key)
    
    # প্রতিটি ফাইলের শিটগুলো ট্যাব আকারে দেখানো
    tabs = st.tabs([f"📄 {s}" for s in sheets])
    
    # যে শিটগুলো ডাটা ইনপুট/এডিটের জন্য নির্ধারিত
    EDITABLE_KEYWORDS = ["ডাটা ইনপুট", "Parts_Data", "Month_1_Input", "Month_2_Input", "Input"]
    
    for tab, sheet_name in zip(tabs, sheets):
        with tab:
            df = load_sheet_from_db(selected_key, sheet_name)
            if df.empty:
                st.info("এই শিটে কোনো ডাটা পাওয়া যায়নি।")
                continue
            
            is_editable = any(k.lower() in sheet_name.lower() for k in EDITABLE_KEYWORDS)
            
            if is_editable:
                st.info(f"✏️ **এডিটেবল শিট ({sheet_name}):** নিচের টেবিলে ডাবল-ক্লিক করে মোবাইল বা কম্পিউটার থেকে সরাসরি তথ্য পরিবর্তন করুন এবং নিচে **Save Changes** বাটনে ক্লিক করুন।")
                edited_df = st.data_editor(
                    df,
                    num_rows="dynamic",
                    use_container_width=True,
                    height=500,
                    key=f"editor_{selected_key}_{sheet_name}"
                )
                if st.button(f"💾 Save Changes ({sheet_name})", type="primary", key=f"save_{selected_key}_{sheet_name}"):
                    update_sheet_in_db(selected_key, sheet_name, edited_df)
                    st.success(f"✅ '{sheet_name}' শিটের পরিবর্তন সফলভাবে সেভ হয়েছে এবং সব ডিভাইসে আপডেট হয়ে যাবে!")
                    st.rerun()
            else:
                st.subheader(f"📊 {sheet_name}")
                st.dataframe(df, use_container_width=True, height=550)
