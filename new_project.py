import numpy as np
import pandas as pd
#import plotly.express as px
#import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="SDI Branch Analytics | Streamlit",
    page_icon="🏢",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
        .main-header {
            background: linear-gradient(90deg, #0F2C59 0%, #0D7377 100%);
            padding: 1.2rem 1.6rem;
            border-radius: 10px;
            color: white;
            margin-bottom: 1rem;
        }
        .main-header h1 { margin: 0; font-size: 1.65rem; font-weight: 700; }
        .main-header p { margin: 0.25rem 0 0 0; font-size: 0.95rem; opacity: 0.92; }
        .branch-banner {
            background: #F8FAFC;
            border: 1px solid #CBD5E1;
            border-left: 6px solid #0F2C59;
            padding: 0.9rem 1.2rem;
            border-radius: 8px;
            margin-bottom: 1rem;
        }
        div[data-testid="stMetric"] {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-left: 4px solid #0D7377;
            padding: 0.7rem 0.95rem;
            border-radius: 8px;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

FALLBACK_ROWS = [
    ["Bayazid Bostami [015]", "General Branch", 647025, 3683190, 0, 1, 2927, 159705, 96025, 376442, 44418039, 0, 0, 0, 134, 1942, 287742, 265270, 1118764, 112411, 1496445, 22472, 2222637, 16178163, 18400800, 105515417, 20946878, 1151, 791, 66.35, 92.19, 98.71, 19.85, 17.44],
    ["Bandartila [074]", "General Branch", 148930, 2395075, 1, 1, 1816, 165270, 70543, 511892, 16714427, 4, 4, 260000, 56, 1424, 104430, 101130, 790324, 47244, 938698, 3300, 2140186, 10951385, 13091571, 83139614, 16785520, 899, 525, 78.41, 96.84, 95.80, 20.19, 15.75],
    ["Shantir Hat [120]", "General Branch", 209806, 3629257, 0, 2, 428, 29450, 30500, 0, 5883050, 1, 1, 300000, 33, 268, 29000, 18250, 301906, 27750, 347906, 10750, 394320, 645090, 1039410, 32777865, 2372703, 219, 49, 62.62, 62.93, 97.04, 7.24, 3.17],
    ["Khulsi Sadar ME [218]", "ME Branch", 1159, 6613210, 0, 0, 21, 110, 1250, 0, 884100, 0, 0, 0, 0, 16, 0, 0, 23750, 0, 23750, 0, 0, 0, 0, 17089339, 0, 16, 0, 76.19, 0.0, 0.0, 0.0, 0.0],
    ["Madarbari ME [219]", "ME Branch", 0, 3434663, 0, 0, 17, 180, 0, 0, 842560, 0, 0, 0, 1, 12, 0, 0, 0, 0, 0, 0, 0, 0, 0, 11523467, 0, 12, 0, 70.59, 0.0, 0.0, 0.0, 0.0],
    ["Chandgoan ME [220]", "ME Branch", 0, 3772045, 0, 0, 20, 0, 0, 0, 1051760, 0, 0, 0, 0, 16, 0, 0, 0, 0, 0, 0, 0, 0, 0, 13195223, 0, 16, 0, 80.00, 0.0, 0.0, 0.0, 0.0],
]

COLUMNS = [
    "Branch Name", "Segment", "Cash in Hand", "Cash at Bank",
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
def load_sdi_data(uploaded_file=None) -> pd.DataFrame:
    if uploaded_file is not None:
        xls = pd.ExcelFile(uploaded_file)
        sheet = "Raw Data" if "Raw Data" in xls.sheet_names else xls.sheet_names[0]
        header_row = 2 if sheet == "Raw Data" else 4
        df = pd.read_excel(uploaded_file, sheet_name=sheet, header=header_row)
        if "Branch Name" in df.columns:
            df = df[df["Branch Name"].notna()].copy()
            df = df[~df["Branch Name"].astype(str).str.contains("Total|Avg", case=False, na=False)]
            if "Segment" not in df.columns:
                df["Segment"] = np.where(
                    df["Branch Name"].astype(str).str.contains("ME", case=False),
                    "ME Branch", "General Branch"
                )
            df = df[[c for c in COLUMNS if c in df.columns]].copy()
        else:
            df = pd.DataFrame(FALLBACK_ROWS, columns=COLUMNS)
    else:
        df = pd.DataFrame(FALLBACK_ROWS, columns=COLUMNS)

    for c in [c for c in df.columns if c not in ("Branch Name", "Segment")]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)

    for pct in ["Borrower Coverage (%)", "OTR (%)", "CRR (%)", "PAR (%)", "Delinquency Rate (%)"]:
        if pct in df.columns and df[pct].max() <= 1.0:
            df[pct] = df[pct] * 100.0

    total_portfolio = df["Loan Outstanding"].sum()
    df["Total Liquidity"] = df["Cash in Hand"] + df["Cash at Bank"]
    df["Net Member Growth"] = df["Member Admission"] - df["Closed Member"]
    df["Portfolio Share (%)"] = np.where(total_portfolio > 0, df["Loan Outstanding"] / total_portfolio * 100, 0)
    df["Savings/Loan (%)"] = np.where(df["Loan Outstanding"] > 0, df["Savings Balance"] / df["Loan Outstanding"] * 100, 0)
    df["Avg Loan / Borrower"] = np.where(df["Total Current Borrower"] > 0, df["Loan Outstanding"] / df["Total Current Borrower"], 0)
    df["Avg Savings / Member"] = np.where(df["Total Current Member"] > 0, df["Savings Balance"] / df["Total Current Member"], 0)
    df["Due Borrower Share (%)"] = np.where(df["Total Current Borrower"] > 0, df["Due Borrower"] / df["Total Current Borrower"] * 100, 0)
    df["Savings Realization (%)"] = np.where(df["Savings Realizable"] > 0, df["Savings Realized"] / df["Savings Realizable"] * 100, 0)
    df["Risk Status"] = np.where(
        df["PAR (%)"] == 0, "Healthy",
        np.where(df["PAR (%)"] < 10, "Watch", "Action")
    )
    return df


# --- Sidebar ---
st.sidebar.title("🎛️ শাখা ও ফিল্টার নিয়ন্ত্রণ")
uploaded = st.sidebar.file_uploader("নতুন SDI Excel ফাইল (.xlsx)", type=["xlsx"])
df_all = load_sdi_data(uploaded)

view_mode = st.sidebar.radio(
    "ভিউ মোড নির্বাচন করুন",
    ["সব শাখা (Regional View)", "একক শাখা ডিপ-ডাইভ (Single Branch)"],
)

selected_segments = st.sidebar.multiselect(
    "সেগমেন্ট", sorted(df_all["Segment"].unique()), default=sorted(df_all["Segment"].unique())
)
df_filtered = df_all[df_all["Segment"].isin(selected_segments)].copy()
if df_filtered.empty:
    st.warning("অন্তত একটি সেগমেন্ট নির্বাচন করুন।")
    st.stop()

focus_branch = st.sidebar.selectbox(
    "ডিপ-ডাইভের জন্য শাখা বেছে নিন",
    options=df_filtered["Branch Name"].tolist(),
)

# --- Header ---
st.markdown(
    """
    <div class="main-header">
        <h1>SOCIETY FOR DEVELOPMENT INITIATIVES (SDI)</h1>
        <p>Branch-Level Analytics & Executive Presentation Dashboard</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# Regional Benchmarks
reg_par = (df_all["Due Loan Outstanding"].sum() / df_all["Loan Outstanding"].sum() * 100) if df_all["Loan Outstanding"].sum() else 0
reg_sl = (df_all["Savings Balance"].sum() / df_all["Loan Outstanding"].sum() * 100) if df_all["Loan Outstanding"].sum() else 0
reg_avg_loan = (df_all["Loan Outstanding"].sum() / df_all["Total Current Borrower"].sum()) if df_all["Total Current Borrower"].sum() else 0

tab_branch, tab_compare, tab_cards, tab_raw = st.tabs([
    "🏢 শাখাভিত্তিক ডিপ-ডাইভ",
    "⚖️ শাখা বনাম শাখা তুলনা",
    "🗂️ ৬ শাখার মিনি-কার্ড",
    "📋 পূর্ণাঙ্গ ডাটা ও এক্সপোর্ট",
])

# --- TAB 1: Single Branch Deep Dive ---
with tab_branch:
    row = df_all[df_all["Branch Name"] == focus_branch].iloc[0]
    st.markdown(
        f"""
        <div class="branch-banner">
            <strong>শাখা:</strong> {row['Branch Name']} &nbsp;|&nbsp;
            <strong>সেগমেন্ট:</strong> {row['Segment']} &nbsp;|&nbsp;
            <strong>ঝুঁকির অবস্থা:</strong> {row['Risk Status']} &nbsp;|&nbsp;
            <strong>পোর্টফোলিও শেয়ার:</strong> {row['Portfolio Share (%)']:.2f}%
        </div>
        """,
        unsafe_allow_html=True,
    )

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("ঋণ স্থিতি (BDT)", f"{row['Loan Outstanding']:,.0f}", f"গড় ঋণী: {row['Avg Loan / Borrower']:,.0f}")
    k2.metric("সঞ্চয় স্থিতি (BDT)", f"{row['Savings Balance']:,.0f}", f"S/L: {row['Savings/Loan (%)']:.1f}% (গড় {reg_sl:.1f}%)")
    k3.metric("মোট তারল্য (BDT)", f"{row['Total Liquidity']:,.0f}", f"ব্যাংক: {row['Cash at Bank']:,.0f}")
    k4.metric("PAR (%)", f"{row['PAR (%)']:.2f}%", f"{row['PAR (%)'] - reg_par:+.2f}% বনাম গড়", delta_color="inverse")
    k5.metric("মোট আদায় (BDT)", f"{row['Total Loan Collection']:,.0f}", f"CRR: {row['CRR (%)']:.2f}% | OTR: {row['OTR (%)']:.2f}%")

    c_left, c_mid, c_right = st.columns(3)

    with c_left:
        fig_liq = go.Figure(data=[go.Pie(
            labels=["Cash in Hand", "Cash at Bank"],
            values=[row["Cash in Hand"], row["Cash at Bank"]],
            hole=0.45,
            marker_colors=["#D97706", "#0F2C59"],
        )])
        fig_liq.update_layout(title="তারল্য বিভাজন (Cash vs Bank)", height=320)
        st.plotly_chart(fig_liq, use_container_width=True)

    with c_mid:
        fig_bor = go.Figure(data=[go.Pie(
            labels=["Regular Paying Borrower", "Due Borrower"],
            values=[row["Regular Paying Borrower"], row["Due Borrower"]],
            hole=0.45,
            marker_colors=["#0D7377", "#B91C1C"],
        )])
        fig_bor.update_layout(title="ঋণী কাঠামো (Regular vs Due)", height=320)
        st.plotly_chart(fig_bor, use_container_width=True)

    with c_right:
        fig_col_mix = go.Figure(data=[go.Bar(
            x=["Regular", "Due", "Advance"],
            y=[row["Regular Loan Col."], row["Loan Due Col."], row["Loan Advance Col."]],
            marker_color=["#0D7377", "#D97706", "#0F2C59"],
            texttemplate="%{y:,.0f}",
            textposition="outside",
        )])
        fig_col_mix.update_layout(title="ঋণ আদায়ের ধরন (BDT)", height=320)
        st.plotly_chart(fig_col_mix, use_container_width=True)

    # Branch briefing note download
    note = (
        f"SDI Branch Briefing: {row['Branch Name']} ({row['Segment']})\n"
        f"- Loan Outstanding: BDT {row['Loan Outstanding']:,.0f} ({row['Portfolio Share (%)']:.2f}% of region)\n"
        f"- Savings Balance: BDT {row['Savings Balance']:,.0f} (Savings/Loan: {row['Savings/Loan (%)']:.1f}%)\n"
        f"- Liquidity (Cash+Bank): BDT {row['Total Liquidity']:,.0f}\n"
        f"- Overdue: BDT {row['Overdue']:,.0f} | PAR: {row['PAR (%)']:.2f}% | Delinquency: {row['Delinquency Rate (%)']:.2f}%\n"
        f"- Borrowers: {row['Total Current Borrower']:.0f} (Due: {row['Due Borrower']:.0f}, {row['Due Borrower Share (%)']:.1f}%)\n"
    )
    st.download_button(
        f"📄 {row['Branch Name']} ব্রিফিং নোট ডাউনলোড (.txt)",
        data=note.encode("utf-8"),
        file_name=f"{row['Branch Name'].replace(' ', '_')}_brief.txt",
        mime="text/plain",
    )

# --- TAB 2: Side-by-Side Comparison ---
with tab_compare:
    col_s1, col_s2 = st.columns(2)
    with col_s1:
        fig_sc = px.scatter(
            df_filtered,
            x="Portfolio Share (%)",
            y="PAR (%)",
            size="Loan Outstanding",
            color="Segment",
            hover_name="Branch Name",
            text="Branch Name",
            title="ঝুঁকি বনাম পোর্টফোলিও আকার (Bubble = Loan Outstanding)",
            color_discrete_map={"General Branch": "#0F2C59", "ME Branch": "#0D7377"},
        )
        fig_sc.update_traces(textposition="top center")
        st.plotly_chart(fig_sc, use_container_width=True)

    with col_s2:
        metric_choice = st.selectbox(
            "তুলনার জন্য মেট্রিক বেছে নিন",
            ["Loan Outstanding", "Savings Balance", "Total Liquidity", "Overdue", "Total Loan Collection", "Avg Loan / Borrower"],
        )
        fig_bar = px.bar(
            df_filtered.sort_values(metric_choice, ascending=True),
            x=metric_choice, y="Branch Name", orientation="h",
            color="Segment", text_auto=",.0f",
            title=f"শাখাভিত্তিক {metric_choice} তুলনা",
            color_discrete_map={"General Branch": "#0F2C59", "ME Branch": "#0D7377"},
        )
        st.plotly_chart(fig_bar, use_container_width=True)

# --- TAB 3: Mini Cards for All Branches ---
with tab_cards:
    cols = st.columns(3)
    for idx, (_, r) in enumerate(df_filtered.iterrows()):
        with cols[idx % 3]:
            with st.container(border=True):
                st.markdown(f"### {r['Branch Name']}")
                st.caption(f"{r['Segment']} • Status: **{r['Risk Status']}**")
                st.write(f"**Loan Outstanding:** {r['Loan Outstanding']:,.0f} BDT ({r['Portfolio Share (%)']:.1f}%)")
                st.write(f"**Savings Balance:** {r['Savings Balance']:,.0f} BDT (S/L: {r['Savings/Loan (%)']:.1f}%)")
                st.write(f"**Liquidity:** {r['Total Liquidity']:,.0f} BDT")
                st.write(f"**Overdue / PAR:** {r['Overdue']:,.0f} BDT | **{r['PAR (%)']:.2f}%**")
                st.write(f"**Borrowers:** {r['Total Current Borrower']:.0f} (Due: {r['Due Borrower']:.0f})")

# --- TAB 4: Full Table & Export ---
with tab_raw:
    display_cols = [
        "Branch Name", "Segment", "Portfolio Share (%)", "Loan Outstanding",
        "Savings Balance", "Savings/Loan (%)", "Total Liquidity", "Overdue",
        "PAR (%)", "Delinquency Rate (%)", "Total Loan Collection", "Risk Status",
    ]
    st.dataframe(
        df_filtered[display_cols].style.format({
            "Portfolio Share (%)": "{:.2f}%",
            "Loan Outstanding": "{:,.0f}",
            "Savings Balance": "{:,.0f}",
            "Savings/Loan (%)": "{:.1f}%",
            "Total Liquidity": "{:,.0f}",
            "Overdue": "{:,.0f}",
            "PAR (%)": "{:.2f}%",
            "Delinquency Rate (%)": "{:.2f}%",
            "Total Loan Collection": "{:,.0f}",
        }),
        use_container_width=True,
        hide_index=True,
    )
    st.download_button(
        "📥 সম্পূর্ণ শাখা বিশ্লেষণ CSV ডাউনলোড",
        data=df_filtered.to_csv(index=False).encode("utf-8-sig"),
        file_name="SDI_Branch_Analytics.csv",
        mime="text/csv",
    )