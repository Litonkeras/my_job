import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

---------------- PAGE CONFIGURATION ----------------

st.set_page_config(
page_title="SDI ঢাকা রিজিওনাল ড্যাসবোর্ড",
page_icon="📊",
layout="wide",
initial_sidebar_state="expanded"
)

---------------- CUSTOM CSS ----------------

st.markdown("""
.main {
background-color: #f8fafc;
}
.kpi-card {
background-color: #ffffff;
padding: 18px 20px;
border-radius: 12px;
box-shadow: 0 2px 8px rgba(0,0,0,0.06);
border-left: 5px solid #1e3a8a;
margin-bottom: 10px;
}
.kpi-title {
font-size: 13px;
color: #64748b;
font-weight: 600;
text-transform: uppercase;
margin-bottom: 5px;
}
.kpi-value {
font-size: 24px;
color: #0f172a;
font-weight: 700;
}
.risk-high {
border-left-color: #dc2626 !important;
}
.risk-good {
border-left-color: #16a34a !important;
}
""", unsafe_allow_html=True)

---------------- DATA LOADING ----------------

@st.cache_data
def load_data(file_path):
# Raw Data শিট লোড (হেডার ২ নম্বর ইনডেক্সে)
raw_df = pd.read_excel(file_path, sheet_name='Raw Data', header=2)
raw_df = raw_df.dropna(subset=['Branch Name'])
raw_df = raw_df[~raw_df['Branch Name'].astype(str).str.contains('Total|Regional', case=False, na=False)]

 
# Branch Analysis শিট লোড
branch_df = pd.read_excel(file_path, sheet_name='Branch Analysis', header=2)
branch_df = branch_df.dropna(subset=['Branch Name'])
branch_df = branch_df[~branch_df['Branch Name'].astype(str).str.contains('Total|Regional', case=False, na=False)]
# কলামের নাম থেকে নতুন লাইন (\n) বাদ দেওয়া
branch_df.columns = [str(c).replace('\n', ' ').strip() for c in branch_df.columns]

# Segment & Insights শিট লোড
seg_df = pd.read_excel(file_path, sheet_name='Segment & Insights', header=2)
seg_df = seg_df.dropna(subset=['Segment']).head(3)

# নিউমেরিক কলাম কনভার্সন
num_cols_raw = [
    'Cash in Hand', 'Cash at Bank', 'Total Current Member', 'Savings Withdraw',
    'Savings Balance', 'Total Current Borrower', 'Current Due', 'Overdue',
    'Total Due', 'Loan Outstanding', 'Due Loan Outstanding',
    'Regular Paying Borrower', 'Due Borrower', 'Borrower Coverage (%)',
    'OTR (%)', 'CRR (%)', 'PAR (%)', 'Delinquency Rate (%)'
]
for col in num_cols_raw:
    if col in raw_df.columns:
        raw_df[col] = pd.to_numeric(raw_df[col], errors='coerce').fillna(0)

return raw_df, branch_df, seg_df
 

FILE_PATH = "Dhaka_Region_Dashboard.xlsx"

try:
raw_df, branch_df, seg_df = load_data(FILE_PATH)
except Exception as e:
st.error(f"ফাইল লোড করতে সমস্যা হয়েছে: {e}")
st.info("অনুগ্রহ করে নিশ্চিত করুন যে 'Dhaka_Region_Dashboard.xlsx' ফাইলটি একই ফোল্ডারে আছে।")
st.stop()

---------------- SIDEBAR FILTERS ----------------

st.sidebar.image("https://img.icons8.com/fluency/96/combo-chart.png", width=64)
st.sidebar.title("ফিল্টার অপশন")

segments = ['সব সেগমেন্ট'] + sorted(raw_df['Segment'].dropna().unique().tolist())
selected_segment = st.sidebar.selectbox("সেগমেন্ট নির্বাচন করুন", segments)

if selected_segment != 'সব সেগমেন্ট':
filtered_raw = raw_df[raw_df['Segment'] == selected_segment]
filtered_branch = branch_df[branch_df['Segment'] == selected_segment]
else:
filtered_raw = raw_df.copy()
filtered_branch = branch_df.copy()

branches = sorted(filtered_raw['Branch Name'].dropna().unique().tolist())
selected_branches = st.sidebar.multiselect("ব্রাঞ্চ নির্বাচন করুন", branches, default=branches)

filtered_raw = filtered_raw[filtered_raw['Branch Name'].isin(selected_branches)]
filtered_branch = filtered_branch[filtered_branch['Branch Name'].isin(selected_branches)]

st.sidebar.markdown("---")
st.sidebar.caption("📅 রিপোর্ট তারিখ: ৩০ নভেম্বর ২০২৬")
st.sidebar.caption("🏢 সংস্থা: Society for Development Initiatives (SDI)")

---------------- HEADER ----------------

st.title("SOCIETY FOR DEVELOPMENT INITIATIVES (SDI)")
st.subheader("রিজিওনাল এক্সিকিউটিভ পারফরম্যান্স ড্যাসবোর্ড — ঢাকা রিজিওন")
st.markdown("---")

if filtered_raw.empty:
st.warning("কোনো ডেটা পাওয়া যায়নি। দয়া করে বাম পাশ থেকে অন্তত একটি ব্রাঞ্চ নির্বাচন করুন।")
st.stop()

---------------- KPI METRICS ----------------

total_loan = filtered_raw['Loan Outstanding'].sum()
total_savings = filtered_raw['Savings Balance'].sum()
total_liquidity = filtered_raw['Cash in Hand'].sum() + filtered_raw['Cash at Bank'].sum()
total_borrowers = int(filtered_raw['Total Current Borrower'].sum())
total_overdue = filtered_raw['Overdue'].sum()
due_loan_out = filtered_raw['Due Loan Outstanding'].sum()
par_ratio = (due_loan_out / total_loan * 100) if total_loan > 0 else 0

def format_bdt(val):
if val >= 1e7:
return f"৳ {val/1e7:.2f} কোটি"
elif val >= 1e5:
return f"৳ {val/1e5:.2f} লক্ষ"
return f"৳ {val:,.0f}"

c1, c2, c3, c4, c5, c6 = st.columns(6)

with c1:
st.markdown(f"""মোট ঋণ স্থিতি{format_bdt(total_loan)}""", unsafe_allow_html=True)
with c2:
st.markdown(f"""মোট সঞ্চয় স্থিতি{format_bdt(total_savings)}""", unsafe_allow_html=True)
with c3:
st.markdown(f"""ক্যাশ ও ব্যাংক লিকুইডিটি{format_bdt(total_liquidity)}""", unsafe_allow_html=True)
with c4:
st.markdown(f"""সক্রিয় ঋণগ্রহীতা{total_borrowers:,} জন""", unsafe_allow_html=True)
with c5:
st.markdown(f"""মোট বকেয়া (Overdue){format_bdt(total_overdue)}""", unsafe_allow_html=True)
with c6:
st.markdown(f"""PAR হার (%){par_ratio:.2f}%""", unsafe_allow_html=True)

st.markdown("", unsafe_allow_html=True)

---------------- CHARTS ROW 1 ----------------

col_left, col_right = st.columns(2)

with col_left:
fig_loan = px.bar(
filtered_raw.sort_values(by='Loan Outstanding', ascending=True),
x='Loan Outstanding',
y='Branch Name',
color='Segment',
orientation='h',
title="ব্রাঞ্চ অনুযায়ী ঋণ স্থিতি (Loan Outstanding)",
text_auto='.2s',
color_discrete_sequence=['#1e3a8a', '#0ea5e9']
)
fig_loan.update_layout(xaxis_title="টাকা (BDT)", yaxis_title="", legend_title="সেগমেন্ট", plot_bgcolor='white')
st.plotly_chart(fig_loan, use_container_width=True)

with col_right:
fig_sav_loan = go.Figure(data=[
go.Bar(name='ঋণ স্থিতি (Loan)', x=filtered_raw['Branch Name'], y=filtered_raw['Loan Outstanding'], marker_color='#2563eb'),
go.Bar(name='সঞ্চয় স্থিতি (Savings)', x=filtered_raw['Branch Name'], y=filtered_raw['Savings Balance'], marker_color='#10b981')
])
fig_sav_loan.update_layout(
barmode='group',
title="ঋণ বনাম সঞ্চয় তুলনা (Loan vs Savings)",
xaxis_title="ব্রাঞ্চ",
yaxis_title="টাকা (BDT)",
plot_bgcolor='white'
)
st.plotly_chart(fig_sav_loan, use_container_width=True)

---------------- CHARTS ROW 2 ----------------

col_l2, col_r2 = st.columns(2)

with col_l2:
fig_par = px.bar(
filtered_raw.sort_values(by='PAR (%)', ascending=False),
x='Branch Name',
y=filtered_raw['PAR (%)'] * 100,
color=filtered_raw['PAR (%)'] * 100,
color_continuous_scale='Reds',
title="ব্রাঞ্চ অনুযায়ী ঝুঁকি হার (PAR %)",
labels={'y': 'PAR (%)', 'x': 'ব্রাঞ্চ'}
)
fig_par.update_traces(texttemplate='%{y:.2f}%', textposition='outside')
fig_par.update_layout(plot_bgcolor='white', coloraxis_showscale=False)
st.plotly_chart(fig_par, use_container_width=True)

with col_r2:
seg_plot = seg_df[seg_df['Segment'] != 'Regional Total'].copy()
fig_pie = px.pie(
seg_plot,
values='Loan Outstanding',
names='Segment',
hole=0.45,
title="সেগমেন্ট অনুযায়ী পোর্টফোলিও শেয়ার (General vs ME)",
color_discrete_sequence=['#1e40af', '#14b8a6']
)
fig_pie.update_traces(textposition='inside', textinfo='percent+label')
st.plotly_chart(fig_pie, use_container_width=True)

---------------- DATA TABS ----------------

st.markdown("### বিস্তারিত রিপোর্ট ও রিস্ক স্কোরকার্ড")
tab1, tab2, tab3 = st.tabs(["📋 ব্রাঞ্চ অ্যানালাইসিস ও রিস্ক স্ট্যাটাস", "📈 সেগমেন্ট তুলনা", "🗄️ সম্পূর্ণ Raw Data"])

with tab1:
st.dataframe(filtered_branch, use_container_width=True, hide_index=True)

with tab2:
st.dataframe(seg_df, use_container_width=True, hide_index=True)

with tab3:
st.dataframe(filtered_raw, use_container_width=True, hide_index=True)

 
# CSV ডাউনলোড বাটন
csv = filtered_raw.to_csv(index=False).encode('utf-8-sig')
st.download_button(
    label="📥 ফিল্টার করা ডেটা CSV হিসেবে ডাউনলোড করুন",
    data=csv,
    file_name="SDI_Dhaka_Filtered_Data.csv",
    mime="text/csv"
)
 