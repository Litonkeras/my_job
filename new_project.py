import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="SDI Regional & Branch Analytics | Streamlit",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
        .main-header {
            background: linear-gradient(90deg, #0F2C59 0%, #0D7377 100%);
            padding: 1.15rem 1.5rem;
            border-radius: 10px;
            color: white;
            margin-bottom: 0.9rem;
        }
        .main-header h1 { margin: 0; font-size: 1.6rem; font-weight: 700; }
        .main-header p { margin: 0.25rem 0 0 0; font-size: 0.92rem; opacity: 0.92; }
        .region-strip {
            background: #F8FAFC;
            border: 1px solid #CBD5E1;
            border-left: 6px solid #0D7377;
            padding: 0.75rem 1rem;
            border-radius: 8px;
            margin-bottom: 0.9rem;
        }
        div[data-testid="stMetric"] {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-left: 4px solid #0F2C59;
            padding: 0.65rem 0.9rem;
            border-radius: 8px;
        }
    </style>
    """,
    unsafe_allow_html=True,
)
# Verified 6 SDI branches (mapped to your requested city/branch labels)
FALLBACK_ROWS = [
    ["Khulshi", "Khulsi Sadar ME [218]", "ME Branch", 1159, 6613210, 0, 0, 21, 110, 1250, 0, 884100, 0, 0, 0, 0, 16, 0, 0, 23750, 0, 23750, 0, 0, 0, 0, 17089339, 0, 16, 0, 76.19, 0.0, 0.0, 0.0, 0.0],
    ["Bayjid bostami", "Bayazid Bostami [015]", "General Branch", 647025, 3683190, 0, 1, 2927, 159705, 96025, 376442, 44418039, 0, 0, 0, 134, 1942, 287742, 265270, 1118764, 112411, 1496445, 22472, 2222637, 16178163, 18400800, 105515417, 20946878, 1151, 791, 66.35, 92.19, 98.71, 19.85, 17.44],
    ["Bondortila", "Bandartila [074]", "General Branch", 148930, 2395075, 1, 1, 1816, 165270, 70543, 511892, 16714427, 4, 4, 260000, 56, 1424, 104430, 101130, 790324, 47244, 938698, 3300, 2140186, 10951385, 13091571, 83139614, 16785520, 899, 525, 78.41, 96.84, 95.80, 20.19, 15.75],
    ["Madarbari", "Madarbari ME [219]", "ME Branch", 0, 3434663, 0, 0, 17, 180, 0, 0, 842560, 0, 0, 0, 1, 12, 0, 0, 0, 0, 0, 0, 0, 0, 0, 11523467, 0, 12, 0, 70.59, 0.0, 0.0, 0.0, 0.0],
    ["Chandgaon", "Chandgoan ME [220]", "ME Branch", 0, 3772045, 0, 0, 20, 0, 0, 0, 1051760, 0, 0, 0, 0, 16, 0, 0, 0, 0, 0, 0, 0, 0, 0, 13195223, 0, 16, 0, 80.00, 0.0, 0.0, 0.0, 0.0],
    ["Shantirhat", "Shantir Hat [120]", "General Branch", 209806, 3629257, 0, 2, 428, 29450, 30500, 0, 5883050, 1, 1, 300000, 33, 268, 29000, 18250, 301906, 27750, 347906, 10750, 394320, 645090, 1039410, 32777865, 2372703, 219, 49, 62.62, 62.93, 97.04, 7.24, 3.17],
]

CITY_COORDS = {
    "Khulshi": (22.3595, 91.8140),
    "Bayjid bostami": (22.3880, 91.8160),
    "Bondortila": (22.2990, 91.7970),
    "Madarbari": (22.3335, 91.8250),
    "Chandgaon": (22.3740, 91.8560),
    "Shantirhat": (22.4260, 91.9380),
}

COLUMNS = [
    "City", "Branch Name", "Segment", "Cash in Hand", "Cash at Bank",
    "Member Admission", "Closed Member", "Total Current Member",
    "Savings Realizable", "Savings Realized", "Savings Withdraw", "Savings Balance",
    "No of Loan Disbursed (Borrower)", "No of Loan Disbursed", "Loan Disbursement",
    "Fully Paid Loan", "Total Current Borrower",
    "Loan Recoverable", "Regular Loan Col.", "Loan Due Col.", "Loan Advance Col.", "Total Loan Collection",
    "Periodical Due", "Current Due", "Overdue", "Total Due",
    "Loan Outstanding", "Due Loan Outstanding",
    "Regular Paying Borrower", "Due Borrower",
    "Borrower Coverage (%)", "OTR (%)", "CRR (%)", "PAR (%)", "Delinquency Rate (%)"
]


@st.cache_data
def load_sdi_data(uploaded_xlsx=None) -> pd.DataFrame:
    if uploaded_xlsx is not None:
        xls = pd.ExcelFile(uploaded_xlsx)
        sheet = "Raw Data" if "Raw Data" in xls.sheet_names else xls.sheet_names[0]
        header_row = 2 if sheet == "Raw Data" else 4
        df = pd.read_excel(uploaded_xlsx, sheet_name=sheet, header=header_row)
        if "Branch Name" in df.columns:
            df = df[df["Branch Name"].notna()].copy()
            df = df[~df["Branch Name"].astype(str).str.contains("Total|Avg", case=False, na=False)]
            if "Segment" not in df.columns:
                df["Segment"] = np.where(
                    df["Branch Name"].astype(str).str.contains("ME", case=False),
                    "ME Branch", "General Branch"
                )
            if "City" not in df.columns:
                def map_city(name):
                    s = str(name).lower()
                    if "khulsi" in s: return "Khulshi"
                    if "bayazid" in s or "bayjid" in s: return "Bayjid bostami"
                    if "bandartila" in s or "bondortila" in s: return "Bondortila"
                    if "madarbari" in s: return "Madarbari"
                    if "chandgoan" in s or "chandgaon" in s: return "Chandgaon"
                    return "Shantirhat"
                df["City"] = df["Branch Name"].map(map_city)
            df = df[[c for c in COLUMNS if c in df.columns]].copy()
        else:
            df = pd.DataFrame(FALLBACK_ROWS, columns=COLUMNS)
    else:
        df = pd.DataFrame(FALLBACK_ROWS, columns=COLUMNS)

    for c in [c for c in df.columns if c not in ("City", "Branch Name", "Segment")]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)

    for pct in ["Borrower Coverage (%)", "OTR (%)", "CRR (%)", "PAR (%)", "Delinquency Rate (%)"]:
        if pct in df.columns and df[pct].max() <= 1.0:
            df[pct] = df[pct] * 100.0

    total_loan = df["Loan Outstanding"].sum()
    df["Total Liquidity"] = df["Cash in Hand"] + df["Cash at Bank"]
    df["Portfolio Share (%)"] = np.where(total_loan > 0, df["Loan Outstanding"] / total_loan * 100, 0)
    df["Savings/Loan (%)"] = np.where(df["Loan Outstanding"] > 0, df["Savings Balance"] / df["Loan Outstanding"] * 100, 0)
    df["Risk Status"] = np.where(
        df["PAR (%)"] == 0, "Healthy",
        np.where(df["PAR (%)"] < 10, "Watch", "Action")
    )
    df["lat"] = df["City"].map(lambda c: CITY_COORDS.get(c, (22.3569, 91.7832))[0])
    df["lon"] = df["City"].map(lambda c: CITY_COORDS.get(c, (22.3569, 91.7832))[1])
    return df


# --- Sidebar Controls ---
st.sidebar.title("🎛️ কন্ট্রোল প্যানেল")
uploaded_xlsx = st.sidebar.file_uploader("SDI Excel ফাইল আপলোড (.xlsx)", type=["xlsx"])
df_region = load_sdi_data(uploaded_xlsx)

city = st.sidebar.selectbox(
    "Choose Branch",
    ["Khulshi", "Bayjid bostami", "Bondortila", "Madarbari", "Chandgaon", "Shantirhat"],
)
st.sidebar.write("Selected city:", city)

selected_segments = st.sidebar.multiselect(
    "সেগমেন্ট ফিল্টার",
    options=sorted(df_region["Segment"].unique()),
    default=sorted(df_region["Segment"].unique()),
)
df_sub = df_region[df_region["Segment"].isin(selected_segments)].copy()
if df_sub.empty:
    st.warning("অন্তত একটি সেগমেন্ট নির্বাচন করুন।")
    st.stop()

if st.sidebar.button("📌 Generate Branch Briefing"):
    st.sidebar.success(f"{city} শাখার ব্রিফিং প্রস্তুত হয়েছে। নিচের ট্যাবে দেখুন।")

# --- Header ---
st.markdown(
    """
    <div class="main-header">
        <h1>SOCIETY FOR DEVELOPMENT INITIATIVES (SDI)</h1>
        <p>Regional 6-Branch Consolidated Overview, Map, Line Chart, Target Simulator & Branch Analytics</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# Always-visible 6-branch summary strip
r_loan = df_region["Loan Outstanding"].sum()
r_sav = df_region["Savings Balance"].sum()
r_liq = df_region["Total Liquidity"].sum()
r_due_loan = df_region["Due Loan Outstanding"].sum()
r_par = (r_due_loan / r_loan * 100) if r_loan else 0.0
r_col = df_region["Total Loan Collection"].sum()

st.markdown(
    f"""
    <div class="region-strip">
        <strong>🌐 অঞ্চলের সারসংক্ষেপ (৬টি শাখা একসাথে):</strong> &nbsp;
        ঋণ স্থিতি: <b>{r_loan:,.0f}</b> &nbsp;|&nbsp;
        সঞ্চয়: <b>{r_sav:,.0f}</b> &nbsp;|&nbsp;
        তারল্য: <b>{r_liq:,.0f}</b> &nbsp;|&nbsp;
        Due Loan: <b>{r_due_loan:,.0f}</b> &nbsp;|&nbsp;
        PAR: <b>{r_par:.2f}%</b> &nbsp;|&nbsp;
        মোট আদায়: <b>{r_col:,.0f}</b>
    </div>
    """,
    unsafe_allow_html=True,
)

tab_reg, tab_map, tab_sim, tab_branch, tab_csv = st.tabs([
    "🌐 ৬ শাখার সমন্বিত অঞ্চল",
    "🗺️ ম্যাপ ও লাইন চার্ট",
    "🎯 টার্গেট vs অ্যাচিভমেন্ট",
    "🏢 নির্বাচিত শাখা (City)",
    "📂 CSV আপলোডার ও ডাটা",
])

# --- TAB 1: Regional Overview ---
with tab_reg:
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("মোট ঋণ স্থিতি", f"{r_loan:,.0f}", f"ঋণী: {df_region['Total Current Borrower'].sum():,.0f}")
    c2.metric("মোট সঞ্চয়", f"{r_sav:,.0f}", f"সদস্য: {df_region['Total Current Member'].sum():,.0f}")
    c3.metric("মোট তারল্য", f"{r_liq:,.0f}", f"ব্যাংক: {df_region['Cash at Bank'].sum():,.0f}")
    c4.metric("অঞ্চল PAR (%)", f"{r_par:.2f}%", f"Overdue: {df_region['Overdue'].sum():,.0f}", delta_color="inverse")
    c5.metric("মোট আদায়", f"{r_col:,.0f}", f"Recoverable: {df_region['Loan Recoverable'].sum():,.0f}")

    col_l, col_r = st.columns(2)
    with col_l:
        fig_all = px.bar(
            df_region.sort_values("Loan Outstanding", ascending=False),
            x="City", y=["Loan Outstanding", "Savings Balance"],
            barmode="group", title="৬ শাখার ঋণ স্থিতি বনাম সঞ্চয়",
            color_discrete_map={"Loan Outstanding": "#0F2C59", "Savings Balance": "#0D7377"},
        )
        st.plotly_chart(fig_all, use_container_width=True)
    with col_r:
        fig_par = px.bar(
            df_region.sort_values("PAR (%)", ascending=False),
            x="City", y="PAR (%)", color="Risk Status", text_auto=".2f",
            title="৬ শাখার PAR (%) তুলনা",
            color_discrete_map={"Healthy": "#1E8449", "Watch": "#D97706", "Action": "#B91C1C"},
        )
        st.plotly_chart(fig_par, use_container_width=True)

# --- TAB 2: Map & Line Chart ---
with tab_map:
    st.subheader("🗺️ শাখার অবস্থান (st.map)")
    only_selected_map = st.checkbox("শুধু নির্বাচিত শাখার অবস্থান দেখান", value=False)
    if only_selected_map:
        map_data = df_region[df_region["City"] == city][["lat", "lon"]]
    else:
        map_data = df_sub[["lat", "lon"]]
    st.map(map_data, zoom=11)

    st.divider()
    st.subheader("📈 শাখাভিত্তিক লাইন চার্ট (st.line_chart)")
    line_metric = st.radio(
        "সূচক বেছে নিন",
        ["দক্ষতা সূচক (%)", "আর্থিক স্থিতি (BDT)"],
        horizontal=True,
    )
    if line_metric == "দক্ষতা সূচক (%)":
        line_data = df_sub.set_index("City")[["Borrower Coverage (%)", "OTR (%)", "CRR (%)", "PAR (%)"]]
    else:
        line_data = df_sub.set_index("City")[["Loan Outstanding", "Savings Balance", "Total Liquidity"]]
    st.line_chart(line_data)

# --- TAB 3: Target vs Achievement ---
with tab_sim:
    st.subheader("🎯 PAR কমানোর সিমুলেটর")
    par_drop = st.slider("টার্গেট PAR কমানো (Percentage Points)", 0.0, 15.0, 5.0, 0.5)
    sim_df = df_region.copy()
    sim_df["Current PAR (%)"] = np.where(sim_df["Loan Outstanding"] > 0, sim_df["Due Loan Outstanding"] / sim_df["Loan Outstanding"] * 100, 0)
    sim_df["Target PAR (Branch Floor 0%)"] = (sim_df["Current PAR (%)"] - par_drop).clip(lower=0.0)
    sim_df["Target Due Loan (Branch)"] = sim_df["Loan Outstanding"] * (sim_df["Target PAR (Branch Floor 0%)"] / 100.0)
    sim_df["Est. Due Loan Reduction"] = (sim_df["Due Loan Outstanding"] - sim_df["Target Due Loan (Branch)"]).clip(lower=0.0)

    reg_target_par = max(0.0, r_par - par_drop)
    reg_reduction_direct = max(0.0, r_due_loan - (r_loan * reg_target_par / 100.0))
    reg_reduction_branch_sum = sim_df["Est. Due Loan Reduction"].sum()

    m1, m2, m3 = st.columns(3)
    m1.metric("বর্তমান অঞ্চল PAR", f"{r_par:.2f}%", f"টার্গেট: {reg_target_par:.2f}%")
    m2.metric("আনুমানিক বকেয়া কমবে (অঞ্চল)", f"{reg_reduction_direct:,.0f}", f"-{par_drop:.1f} pp")
    m3.metric("শাখাভিত্তিক (০% ফ্লোর) কমবে", f"{reg_reduction_branch_sum:,.0f}", "ME শাখা ০% ধরে")

    st.dataframe(
        sim_df[["City", "Branch Name", "Due Loan Outstanding", "Current PAR (%)", "Target PAR (Branch Floor 0%)", "Est. Due Loan Reduction"]].style.format({
            "Due Loan Outstanding": "{:,.0f}",
            "Current PAR (%)": "{:.2f}%",
            "Target PAR (Branch Floor 0%)": "{:.2f}%",
            "Est. Due Loan Reduction": "{:,.0f}",
        }),
        use_container_width=True,
        hide_index=True,
    )

# --- TAB 4: Selected City / Branch ---
with tab_branch:
    matched = df_region[df_region["City"] == city]
    row = matched.iloc[0] if not matched.empty else df_region.iloc[0]
    st.write("Selected city:", city)
    st.caption(f"পূর্ণ নাম: {row['Branch Name']} • সেগমেন্ট: {row['Segment']} • স্ট্যাটাস: {row['Risk Status']}")

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("ঋণ স্থিতি", f"{row['Loan Outstanding']:,.0f}", f"শেয়ার: {row['Portfolio Share (%)']:.1f}%")
    k2.metric("সঞ্চয় স্থিতি", f"{row['Savings Balance']:,.0f}", f"S/L: {row['Savings/Loan (%)']:.1f}%")
    k3.metric("তারল্য", f"{row['Total Liquidity']:,.0f}", f"ব্যাংক: {row['Cash at Bank']:,.0f}")
    k4.metric("PAR (%)", f"{row['PAR (%)']:.2f}%", f"Overdue: {row['Overdue']:,.0f}", delta_color="inverse")

    if st.button("📄 Download Branch Summary TXT"):
        summary_txt = (
            f"City: {city}\nBranch: {row['Branch Name']}\n"
            f"Loan Outstanding: {row['Loan Outstanding']:,.0f}\n"
            f"Savings Balance: {row['Savings Balance']:,.0f}\n"
            f"PAR (%): {row['PAR (%)']:.2f}%\n"
        )
        st.download_button("Save TXT", summary_txt.encode("utf-8"), file_name=f"{city}_summary.txt")

# --- TAB 5: CSV Uploader ---
with tab_csv:
    st.subheader("📂 CSV ফাইল আপলোড ও প্রিভিউ")
    file = st.file_uploader("Upload a CSV file", type=["csv"])
    if file is not None:
        csv_df = pd.read_csv(file)
        st.dataframe(csv_df, use_container_width=True)
    else:
        st.info("একটি CSV ফাইল আপলোড করলে তা এখানে দেখাবে। নিচে বর্তমান অঞ্চলের CSV ডাউনলোড করতে পারেন।")
        st.download_button(
            "📥 Download Regional CSV",
            df_region.to_csv(index=False).encode("utf-8-sig"),
            file_name="SDI_Regional_Data.csv",
            mime="text/csv",
        )