import os
import json
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go

# ---------------------------------------------------------
# পেজ কনফিগারেশন ও কাস্টম সিএসএস (মোবাইল ও ডেস্কটপ ফ্রেন্ডলি)
# ---------------------------------------------------------
st.set_page_config(
    page_title="খুলশী অঞ্চল বাজেট ড্যাশবোর্ড (FY 2026-27)",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    .main-header {
        background: linear-gradient(135deg, #0f4c81 0%, #1b6ca8 100%);
        color: white;
        padding: 18px 24px;
        border-radius: 12px;
        margin-bottom: 18px;
        box-shadow: 0 4px 10px rgba(0,0,0,0.08);
    }
    .main-header h1 {
        margin: 0;
        font-size: 1.6rem;
        font-weight: 700;
    }
    .main-header p {
        margin: 6px 0 0 0;
        font-size: 0.95rem;
        opacity: 0.9;
    }
    .kpi-card {
        background-color: #ffffff;
        border-left: 5px solid #1b6ca8;
        border-radius: 10px;
        padding: 14px 16px;
        box-shadow: 0 2px 6px rgba(0,0,0,0.06);
        margin-bottom: 12px;
    }
    .kpi-title {
        font-size: 0.85rem;
        color: #555555;
        font-weight: 600;
        margin-bottom: 4px;
    }
    .kpi-value {
        font-size: 1.25rem;
        font-weight: 700;
        color: #0f4c81;
    }
    .kpi-sub {
        font-size: 0.78rem;
        color: #666666;
        margin-top: 4px;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        flex-wrap: wrap;
    }
    .stTabs [data-baseweb="tab"] {
        background-color: #f0f4f8;
        border-radius: 8px 8px 0 0;
        padding: 8px 14px;
        font-weight: 600;
    }
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------
# স্থায়ী ডাটা স্টোরেজ (ডিলিট না করা পর্যন্ত তথ্য সেভ থাকবে)
# ---------------------------------------------------------
DATA_DIR = "saved_khulshi_data"
os.makedirs(DATA_DIR, exist_ok=True)

META_FILE = os.path.join(DATA_DIR, "meta.json")
EXCEL_BACKUP = os.path.join(DATA_DIR, "uploaded_workbook.xlsx")
FILES = {
    "budget_vs_ach": os.path.join(DATA_DIR, "budget_vs_ach.pkl"),
    "monthly_target": os.path.join(DATA_DIR, "monthly_target.pkl"),
    "achievement_input": os.path.join(DATA_DIR, "achievement_input.pkl"),
    "branch_comparison": os.path.join(DATA_DIR, "branch_comparison.pkl"),
}

MONTH_COLS = [
    "Jul-26", "Aug-26", "Sep-26", "Oct-26", "Nov-26", "Dec-26",
    "Jan-27", "Feb-27", "Mar-27", "Apr-27", "May-27", "Jun-27"
]

# যেসব KPI-তে বার্ষিক মোট (Sum) না নিয়ে সর্বশেষ/সর্বোচ্চ স্থিতি (Stock) নিতে হয়
STOCK_KPIS_KEYWORDS = [
    "Active Branches", "Net Samity", "Net Members", "Net Borrowers",
    "Loan Outstanding", "Savings Balance", "Savings Used"
]

def is_stock_kpi(kpi_name: str) -> bool:
    name = str(kpi_name)
    return any(k.lower() in name.lower() for k in STOCK_KPIS_KEYWORDS)

def parse_excel_workbook(file_obj):
    """Khulshi Region Budget Dashboard 26-27.xlsx থেকে ৪টি মূল ডাটা টেবিল ক্লিন করে বের করে।"""
    xls = pd.ExcelFile(file_obj)

    # ১. Budget vs Achievement
    bva_raw = pd.read_excel(xls, sheet_name="Budget vs Achievement", header=None)
    bva = bva_raw.iloc[3:18, 0:10].copy()
    bva.columns = [
        "Sl", "KPI", "Base (Jun-26)", "Annual Target", "Total Achieved",
        "Achievement %", "Remaining / Gap", "Status", "Target Growth %", "Actual Growth %"
    ]
    bva = bva.reset_index(drop=True)
    for col in ["Base (Jun-26)", "Annual Target", "Total Achieved", "Achievement %", "Remaining / Gap", "Target Growth %", "Actual Growth %"]:
        bva[col] = pd.to_numeric(bva[col], errors="coerce").fillna(0)

    # ২. Monthly Target
    mt_raw = pd.read_excel(xls, sheet_name="Monthly Target", header=None)
    mt = mt_raw.iloc[3:18, 0:14].copy()
    mt.columns = ["Sl", "KPI"] + MONTH_COLS
    mt = mt.reset_index(drop=True)
    for col in MONTH_COLS:
        mt[col] = pd.to_numeric(mt[col], errors="coerce").fillna(0)

    # ৩. Achievement Input
    ai_raw = pd.read_excel(xls, sheet_name="Achievement Input", header=None)
    ai = ai_raw.iloc[4:19, 0:14].copy()
    ai.columns = ["Sl", "KPI"] + MONTH_COLS
    ai = ai.reset_index(drop=True)
    for col in MONTH_COLS:
        ai[col] = pd.to_numeric(ai[col], errors="coerce").fillna(0)

    # ৪. Branch Comparison
    bc_raw = pd.read_excel(xls, sheet_name="Branch Comparison", header=None)
    bc = bc_raw.iloc[3:9, 0:9].copy()
    bc.columns = [
        "Sl", "Branch Name", "Net Members (Target)", "Net Borrowers (Target)",
        "Loan Disbursement (Target)", "Loan Recovery (Target)",
        "Loan Outstanding (Target)", "Savings Balance (Target)", "Surplus Income (Target)"
    ]
    bc = bc.reset_index(drop=True)
    for col in bc.columns[2:]:
        bc[col] = pd.to_numeric(bc[col], errors="coerce").fillna(0)

    return bva, mt, ai, bc

def save_all_data(bva, mt, ai, bc, filename="Khulshi Region Budget Dashboard 26-27.xlsx"):
    bva.to_pickle(FILES["budget_vs_ach"])
    mt.to_pickle(FILES["monthly_target"])
    ai.to_pickle(FILES["achievement_input"])
    bc.to_pickle(FILES["branch_comparison"])
    with open(META_FILE, "w", encoding="utf-8") as f:
        json.dump({"filename": filename}, f, ensure_ascii=False)

def load_all_data():
    if all(os.path.exists(p) for p in FILES.values()):
        bva = pd.read_pickle(FILES["budget_vs_ach"])
        mt = pd.read_pickle(FILES["monthly_target"])
        ai = pd.read_pickle(FILES["achievement_input"])
        bc = pd.read_pickle(FILES["branch_comparison"])
        meta = {}
        if os.path.exists(META_FILE):
            with open(META_FILE, "r", encoding="utf-8") as f:
                meta = json.load(f)
        return bva, mt, ai, bc, meta.get("filename", "Saved Workbook")
    return None, None, None, None, None

def delete_all_data():
    for p in list(FILES.values()) + [META_FILE, EXCEL_BACKUP]:
        if os.path.exists(p):
            os.remove(p)

def calculate_summary(bva_df, mt_df, ai_df):
    """মাসিক টার্গেট ও অর্জন থেকে স্বয়ংক্রিয়ভাবে বার্ষিক সারাংশ হিসাব করে।"""
    rows = []
    for i in range(len(mt_df)):
        sl = mt_df.loc[i, "Sl"]
        kpi = mt_df.loc[i, "KPI"]
        base_val = bva_df.loc[i, "Base (Jun-26)"] if i < len(bva_df) else 0

        m_target = [mt_df.loc[i, m] for m in MONTH_COLS]
        m_ach = [ai_df.loc[i, m] for m in MONTH_COLS]

        if is_stock_kpi(kpi):
            # সর্বশেষ যে মাসে মান শূন্যের চেয়ে বড়
            nonzero_t = [v for v in m_target if v != 0]
            nonzero_a = [v for v in m_ach if v != 0]
            annual_target = nonzero_t[-1] if nonzero_t else 0
            total_achieved = nonzero_a[-1] if nonzero_a else 0
        else:
            annual_target = sum(m_target)
            total_achieved = sum(m_ach)

        ach_pct = (total_achieved / annual_target * 100) if annual_target != 0 else 0
        gap = annual_target - total_achieved
        target_growth = ((annual_target - base_val) / base_val * 100) if base_val != 0 else 0
        actual_growth = ((total_achieved - base_val) / base_val * 100) if base_val != 0 else 0

        if ach_pct >= 90:
            status = "🟢 On Track"
        elif ach_pct >= 50:
            status = "🟡 In Progress"
        else:
            status = "🔴 Lagging"

        rows.append({
            "Sl": sl,
            "KPI": kpi,
            "Base (Jun-26)": base_val,
            "Annual Target": annual_target,
            "Total Achieved": total_achieved,
            "Achievement %": ach_pct,
            "Remaining / Gap": gap,
            "Status": status,
            "Target Growth %": target_growth,
            "Actual Growth %": actual_growth,
        })
    return pd.DataFrame(rows)

def format_bd_number(val):
    if abs(val) >= 1e7:
        return f"{val/1e7:.2f} কোটি"
    elif abs(val) >= 1e5:
        return f"{val/1e5:.2f} লক্ষ"
    return f"{val:,.0f}"

# ---------------------------------------------------------
# সাইডবার: ফাইল আপলোড, স্থায়ী সংরক্ষণ ও ডিলিট অপশন
# ---------------------------------------------------------
with st.sidebar:
    st.markdown("### 📂 ফাইল ম্যানেজমেন্ট")
    uploaded_file = st.file_uploader(
        "Excel ফাইল আপলোড করুন (.xlsx)",
        type=["xlsx"],
        help="Khulshi Region Budget Dashboard 26-27.xlsx ফাইলটি আপলোড করলে তা স্থায়ীভাবে সেভ থাকবে।"
    )

    if uploaded_file is not None:
        if st.button("💾 ফাইলটি সেভ ও লোড করুন", use_container_width=True, type="primary"):
            try:
                with open(EXCEL_BACKUP, "wb") as f:
                    f.write(uploaded_file.getbuffer())
                bva_u, mt_u, ai_u, bc_u = parse_excel_workbook(uploaded_file)
                save_all_data(bva_u, mt_u, ai_u, bc_u, filename=uploaded_file.name)
                st.success("✅ ফাইলটি স্থায়ীভাবে সেভ হয়েছে!")
                st.rerun()
            except Exception as e:
                st.error(f"ফাইল পড়তে সমস্যা হয়েছে: {e}")

    st.divider()
    bva_saved, mt_saved, ai_saved, bc_saved, saved_name = load_all_data()
    if saved_name:
        st.info(f"📌 **সংরক্ষিত ফাইল:**\n{saved_name}\n\n*(ডিলিট না করা পর্যন্ত তথ্য মুছবে না)*")
        st.markdown("---")
        with st.expander("🗑️ ডাটা মুছে ফেলতে চান?"):
            st.warning("নিচের বাটনে ক্লিক করলে ওয়েবসাইটে সেভ করা সকল তথ্য স্থায়ীভাবে মুছে যাবে।")
            if st.button("❌ সকল তথ্য ডিলিট করুন", type="secondary", use_container_width=True):
                delete_all_data()
                st.success("সকল তথ্য মুছে ফেলা হয়েছে।")
                st.rerun()
    else:
        st.warning("বর্তমানে কোনো ফাইল সেভ নেই। উপরে Excel ফাইলটি আপলোড করে 'সেভ ও লোড করুন' বাটনে ক্লিক করুন।")

# ---------------------------------------------------------
# হেডার
# ---------------------------------------------------------
st.markdown("""
<div class="main-header">
    <h1>📊 খুলশী অঞ্চল বাজেট ও অর্জন ড্যাশবোর্ড (FY 2026–2027)</h1>
    <p>আঞ্চলিক ও শাখাভিত্তিক লক্ষ্যমাত্রা, মাসিক অর্জন এডিটিং, MoM তুলনা এবং আলাদা স্লাইডে গ্রাফিক্যাল বিশ্লেষণ</p>
</div>
""", unsafe_allow_html=True)

if mt_saved is None:
    st.info("👈 শুরু করতে বাম পাশের সাইডবার থেকে আপনার **Khulshi Region Budget Dashboard 26-27.xlsx** ফাইলটি আপলোড করুন।")
    st.stop()

# স্বয়ংক্রিয় সামারি ক্যালকুলেশন
summary_df = calculate_summary(bva_saved, mt_saved, ai_saved)

# ---------------------------------------------------------
# প্রধান ট্যাবসমূহ (গ্রাফের জন্য আলাদা স্লাইড ট্যাব)
# ---------------------------------------------------------
tab_exec, tab_edit_target, tab_edit_ach, tab_mom, tab_branch, tab_charts = st.tabs([
    "🏠 আঞ্চলিক সামারি (Executive)",
    "🎯 মান্থলি টার্গেট (এডিট)",
    "✍️ অর্জন ইনপুট (এডিট)",
    "📅 Month-over-Month তুলনা",
    "🏢 শাখাভিত্তিক তুলনা",
    "📈 গ্রাফিক্যাল স্লাইড (Charts)"
])

# ==================== ট্যাব ১: Executive Summary ====================
with tab_exec:
    st.subheader("মূল KPI হাইলাইটস (FY 2026–27)")

    kpi_highlights = [
        ("Loan Disbursement (ঋণ বিতরণ)", "ঋণ বিতরণ"),
        ("Loan Recovery / Realization (ঋণ আদায়)", "ঋণ আদায়"),
        ("Loan Outstanding (ঋণ স্থিতি)", "ঋণ স্থিতি"),
        ("Surplus Income (উদ্বৃত্ত আয়)", "উদ্বৃত্ত আয়"),
    ]
    cols = st.columns(4)
    for idx, (full_name, short_title) in enumerate(kpi_highlights):
        row = summary_df[summary_df["KPI"].str.contains(full_name.split(" (")[0], case=False, na=False)]
        if not row.empty:
            r = row.iloc[0]
            with cols[idx]:
                st.markdown(f"""
                <div class="kpi-card">
                    <div class="kpi-title">{short_title}</div>
                    <div class="kpi-value">{format_bd_number(r['Total Achieved'])}</div>
                    <div class="kpi-sub">টার্গেট: {format_bd_number(r['Annual Target'])} | অর্জন: <b>{r['Achievement %']:.1f}%</b></div>
                    <div class="kpi-sub">ঘাটতি: {format_bd_number(r['Remaining / Gap'])} | {r['Status']}</div>
                </div>
                """, unsafe_allow_html=True)

    st.markdown("### বাজেট বনাম অর্জন ও ঘাটতি বিশ্লেষণ (সকল ১৫টি KPI)")

    def color_variance(val):
        if isinstance(val, (int, float)):
            if val >= 90:
                return "background-color: #d4edda; color: #155724; font-weight: bold;"
            elif val >= 50:
                return "background-color: #fff3cd; color: #856404;"
            else:
                return "background-color: #f8d7da; color: #721c24;"
        return ""

    display_summary = summary_df.copy()
    styled_summary = display_summary.style.format({
        "Base (Jun-26)": "{:,.0f}",
        "Annual Target": "{:,.0f}",
        "Total Achieved": "{:,.0f}",
        "Achievement %": "{:.1f}%",
        "Remaining / Gap": "{:,.0f}",
        "Target Growth %": "{:.1f}%",
        "Actual Growth %": "{:.1f}%",
    }).map(color_variance, subset=["Achievement %"])

    st.dataframe(styled_summary, use_container_width=True, hide_index=True, height=560)

# ==================== ট্যাব ২: মান্থলি টার্গেট এডিট ====================
with tab_edit_target:
    st.subheader("🎯 মাসিক বাজেট টার্গেট এডিট করুন (মোবাইল ও কম্পিউটার ফ্রেন্ডলি)")
    st.caption("যেকোনো ঘরে ডাবল-ক্লিক বা ট্যাপ করে সংখ্যা পরিবর্তন করুন এবং নিচের 'টার্গেট সেভ করুন' বাটনে চাপ দিন।")

    edited_mt = st.data_editor(
        mt_saved,
        use_container_width=True,
        hide_index=True,
        num_rows="fixed",
        disabled=["Sl", "KPI"],
        key="editor_monthly_target",
        height=560
    )

    if st.button("💾 মান্থলি টার্গেট সেভ করুন", type="primary"):
        save_all_data(bva_saved, edited_mt, ai_saved, bc_saved, filename=saved_name)
        st.success("✅ মান্থলি টার্গেট সফলভাবে সেভ ও আপডেট হয়েছে!")
        st.rerun()

# ==================== ট্যাব ৩: অর্জন ইনপুট এডিট ====================
with tab_edit_ach:
    st.subheader("✍️ মাসিক বাস্তব অর্জন (Achievement) এডিট করুন")
    st.caption("কম্পিউটার বা মোবাইল থেকে সরাসরি মাসিক অর্জনের সংখ্যা বসান। সেভ করার সাথে সাথে পুরো ড্যাশবোর্ড আপডেট হয়ে যাবে।")

    edited_ai = st.data_editor(
        ai_saved,
        use_container_width=True,
        hide_index=True,
        num_rows="fixed",
        disabled=["Sl", "KPI"],
        key="editor_achievement_input",
        height=560
    )

    if st.button("💾 বাস্তব অর্জন সেভ করুন", type="primary"):
        save_all_data(bva_saved, mt_saved, edited_ai, bc_saved, filename=saved_name)
        st.success("✅ মাসিক বাস্তব অর্জন সফলভাবে সেভ ও আপডেট হয়েছে!")
        st.rerun()

# ==================== ট্যাব ৪: Month-over-Month তুলনা ====================
with tab_mom:
    st.subheader("📅 মাস-ওভার-মাস (MoM) টার্গেট বাস্তবায়ন তুলনা")
    selected_kpi_mom = st.selectbox("যেকোনো একটি KPI নির্বাচন করুন:", mt_saved["KPI"].tolist())

    idx = mt_saved[mt_saved["KPI"] == selected_kpi_mom].index[0]
    t_vals = [mt_saved.loc[idx, m] for m in MONTH_COLS]
    a_vals = [ai_saved.loc[idx, m] for m in MONTH_COLS]

    mom_rows = []
    for i, m in enumerate(MONTH_COLS):
        t = t_vals[i]
        a = a_vals[i]
        var = a - t
        pct = (a / t * 100) if t != 0 else 0
        prev_a = a_vals[i - 1] if i > 0 else 0
        mom_growth = ((a - prev_a) / prev_a * 100) if (i > 0 and prev_a != 0) else 0
        mom_rows.append({
            "মাস": m,
            "বাজেট টার্গেট": t,
            "বাস্তব অর্জন": a,
            "পার্থক্য (Variance)": var,
            "অর্জন %": pct,
            "পূর্ববর্তী মাসের সাথে পরিবর্তন %": mom_growth
        })

    mom_df = pd.DataFrame(mom_rows)

    def color_pos_neg(val):
        if isinstance(val, (int, float)):
            if val > 0:
                return "background-color: #d4edda; color: #155724;"
            elif val < 0:
                return "background-color: #f8d7da; color: #721c24;"
        return ""

    styled_mom = mom_df.style.format({
        "বাজেট টার্গেট": "{:,.0f}",
        "বাস্তব অর্জন": "{:,.0f}",
        "পার্থক্য (Variance)": "{:+,.0f}",
        "অর্জন %": "{:.1f}%",
        "পূর্ববর্তী মাসের সাথে পরিবর্তন %": "{:+.1f}%"
    }).map(color_pos_neg, subset=["পার্থক্য (Variance)", "পূর্ববর্তী মাসের সাথে পরিবর্তন %"])

    st.dataframe(styled_mom, use_container_width=True, hide_index=True, height=460)

# ==================== ট্যাব ৫: শাখাভিত্তিক তুলনা ====================
with tab_branch:
    st.subheader("🏢 শাখাভিত্তিক বার্ষিক বাজেট লক্ষ্যমাত্রা (খুলশী অঞ্চল)")
    st.caption("Bayzid Bostami, Khulshi, Chandgaon, Madarbari, Shantirhat এবং Bondartila শাখার তুলনামূলক চিত্র।")

    edited_bc = st.data_editor(
        bc_saved,
        use_container_width=True,
        hide_index=True,
        num_rows="fixed",
        disabled=["Sl"],
        key="editor_branch"
    )

    if st.button("💾 শাখাভিত্তিক টার্গেট সেভ করুন"):
        save_all_data(bva_saved, mt_saved, ai_saved, edited_bc, filename=saved_name)
        st.success("✅ শাখাভিত্তিক তথ্য সেভ হয়েছে!")
        st.rerun()

    st.markdown("#### মোট (সব শাখা)")
    totals = edited_bc.iloc[:, 2:].sum()
    t_df = pd.DataFrame([totals], index=["TOTAL (সব শাখা)"])
    st.dataframe(t_df.style.format("{:,.0f}"), use_container_width=True)

# ==================== ট্যাব ৬: গ্রাফিক্যাল স্লাইড (আলাদা পেজ) ====================
with tab_charts:
    st.subheader("📈 গ্রাফিক্যাল স্লাইড ও ভিজ্যুয়াল রিপোর্ট")
    slide_choice = st.radio(
        "স্লাইড নির্বাচন করুন:",
        [
            "স্লাইড ১: আঞ্চলিক টার্গেট বনাম অর্জন (%)",
            "স্লাইড ২: মাসিক টার্গেট বনাম অর্জন ট্রেন্ড",
            "স্লাইড ৩: শাখাভিত্তিক বাজেট তুলনা"
        ],
        horizontal=True
    )

    if slide_choice == "স্লাইড ১: আঞ্চলিক টার্গেট বনাম অর্জন (%)":
        chart_df = summary_df.copy()
        fig1 = px.bar(
            chart_df,
            x="Achievement %",
            y="KPI",
            orientation="h",
            text=chart_df["Achievement %"].apply(lambda x: f"{x:.1f}%"),
            color="Achievement %",
            color_continuous_scale=["#d9534f", "#f0ad4e", "#5cb85c"],
            title="KPI ভিত্তিক বার্ষিক লক্ষ্যমাত্রা অর্জনের শতকরা হার (%)"
        )
        fig1.update_layout(height=600, yaxis=dict(autorange="reversed"))
        st.plotly_chart(fig1, use_container_width=True)

    elif slide_choice == "স্লাইড ২: মাসিক টার্গেট বনাম অর্জন ট্রেন্ড":
        sel_kpi_chart = st.selectbox("ট্রেন্ড দেখার জন্য KPI বাছাই করুন:", mt_saved["KPI"].tolist(), key="chart_kpi_sel")
        c_idx = mt_saved[mt_saved["KPI"] == sel_kpi_chart].index[0]
        fig2 = go.Figure()
        fig2.add_trace(go.Bar(
            x=MONTH_COLS,
            y=[mt_saved.loc[c_idx, m] for m in MONTH_COLS],
            name="বাজেট টার্গেট",
            marker_color="#1b6ca8"
        ))
        fig2.add_trace(go.Scatter(
            x=MONTH_COLS,
            y=[ai_saved.loc[c_idx, m] for m in MONTH_COLS],
            name="বাস্তব অর্জন",
            mode="lines+markers",
            line=dict(color="#28a745", width=3),
            marker=dict(size=8)
        ))
        fig2.update_layout(
            title=f"মাসিক টার্গেট বনাম অর্জন: {sel_kpi_chart}",
            xaxis_title="মাস (FY 2026-27)",
            yaxis_title="পরিমাণ",
            height=480,
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
        )
        st.plotly_chart(fig2, use_container_width=True)

    elif slide_choice == "স্লাইড ৩: শাখাভিত্তিক বাজেট তুলনা":
        metric_col = st.selectbox(
            "তুলনার বিষয় নির্বাচন করুন:",
            bc_saved.columns[2:].tolist()
        )
        fig3 = px.bar(
            bc_saved,
            x="Branch Name",
            y=metric_col,
            color="Branch Name",
            text_auto=".2s",
            title=f"শাখাভিত্তিক {metric_col}"
        )
        fig3.update_layout(height=480, showlegend=False)
        st.plotly_chart(fig3, use_container_width=True)
