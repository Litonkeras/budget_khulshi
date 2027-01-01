import os
import json
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go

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
    .main-header h1 { margin: 0; font-size: 1.55rem; font-weight: 700; }
    .main-header p { margin: 6px 0 0 0; font-size: 0.92rem; opacity: 0.92; }
    .kpi-card {
        background-color: #ffffff;
        border-left: 5px solid #1b6ca8;
        border-radius: 10px;
        padding: 14px 16px;
        box-shadow: 0 2px 6px rgba(0,0,0,0.06);
        margin-bottom: 12px;
    }
    .kpi-title { font-size: 0.85rem; color: #555; font-weight: 600; margin-bottom: 4px; }
    .kpi-value { font-size: 1.25rem; font-weight: 700; color: #0f4c81; }
    .kpi-sub { font-size: 0.78rem; color: #666; margin-top: 4px; }
</style>
""", unsafe_allow_html=True)

DATA_DIR = "saved_khulshi_data"
os.makedirs(DATA_DIR, exist_ok=True)

META_FILE = os.path.join(DATA_DIR, "meta.json")
EXCEL_BACKUP = os.path.join(DATA_DIR, "uploaded_workbook.xlsx")
FILES = {
    "budget_vs_ach": os.path.join(DATA_DIR, "budget_vs_ach.pkl"),
    "monthly_target": os.path.join(DATA_DIR, "monthly_target.pkl"),
    "achievement_input": os.path.join(DATA_DIR, "achievement_input.pkl"),
    "branch_comparison": os.path.join(DATA_DIR, "branch_comparison.pkl"),
    "branch_achievement": os.path.join(DATA_DIR, "branch_achievement.pkl"),
}

MONTH_COLS = [
    "Jul-26", "Aug-26", "Sep-26", "Oct-26", "Nov-26", "Dec-26",
    "Jan-27", "Feb-27", "Mar-27", "Apr-27", "May-27", "Jun-27"
]

STOCK_KPIS_KEYWORDS = [
    "Active Branches", "Net Samity", "Net Members", "Net Borrowers",
    "Loan Outstanding", "Savings Balance", "Savings Used"
]

def is_stock_kpi(kpi_name: str) -> bool:
    name = str(kpi_name)
    return any(k.lower() in name.lower() for k in STOCK_KPIS_KEYWORDS)

def parse_excel_workbook(file_obj):
    xls = pd.ExcelFile(file_obj)

    bva_raw = pd.read_excel(xls, sheet_name="Budget vs Achievement", header=None)
    bva = bva_raw.iloc[3:18, 0:10].copy()
    bva.columns = [
        "Sl", "KPI", "Base (Jun-26)", "Annual Target", "Total Achieved",
        "Achievement %", "Remaining / Gap", "Status", "Target Growth %", "Actual Growth %"
    ]
    bva = bva.reset_index(drop=True)
    for col in ["Base (Jun-26)", "Annual Target", "Total Achieved", "Achievement %", "Remaining / Gap", "Target Growth %", "Actual Growth %"]:
        bva[col] = pd.to_numeric(bva[col], errors="coerce").fillna(0)

    mt_raw = pd.read_excel(xls, sheet_name="Monthly Target", header=None)
    mt = mt_raw.iloc[3:18, 0:14].copy()
    mt.columns = ["Sl", "KPI"] + MONTH_COLS
    mt = mt.reset_index(drop=True)
    for col in MONTH_COLS:
        mt[col] = pd.to_numeric(mt[col], errors="coerce").fillna(0)

    ai_raw = pd.read_excel(xls, sheet_name="Achievement Input", header=None)
    ai = ai_raw.iloc[4:19, 0:14].copy()
    ai.columns = ["Sl", "KPI"] + MONTH_COLS
    ai = ai.reset_index(drop=True)
    for col in MONTH_COLS:
        ai[col] = pd.to_numeric(ai[col], errors="coerce").fillna(0)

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

    # শাখাভিত্তিক অর্জন টেবিল (শুরুতে ০ দিয়ে তৈরি, পরে এডিট করে সেভ করা যাবে)
    ba = pd.DataFrame({
        "Sl": bc["Sl"],
        "Branch Name": bc["Branch Name"],
        "Net Members (Ach)": 0.0,
        "Net Borrowers (Ach)": 0.0,
        "Loan Disbursement (Ach)": 0.0,
        "Loan Recovery (Ach)": 0.0,
        "Loan Outstanding (Ach)": 0.0,
        "Savings Balance (Ach)": 0.0,
        "Surplus Income (Ach)": 0.0,
    })

    return bva, mt, ai, bc, ba

def save_all_data(bva, mt, ai, bc, ba, filename="Khulshi Region Budget Dashboard 26-27.xlsx"):
    bva.to_pickle(FILES["budget_vs_ach"])
    mt.to_pickle(FILES["monthly_target"])
    ai.to_pickle(FILES["achievement_input"])
    bc.to_pickle(FILES["branch_comparison"])
    ba.to_pickle(FILES["branch_achievement"])
    with open(META_FILE, "w", encoding="utf-8") as f:
        json.dump({"filename": filename}, f, ensure_ascii=False)

def load_all_data():
    req_keys = ["budget_vs_ach", "monthly_target", "achievement_input", "branch_comparison"]
    if all(os.path.exists(FILES[k]) for k in req_keys):
        bva = pd.read_pickle(FILES["budget_vs_ach"])
        mt = pd.read_pickle(FILES["monthly_target"])
        ai = pd.read_pickle(FILES["achievement_input"])
        bc = pd.read_pickle(FILES["branch_comparison"])
        if os.path.exists(FILES["branch_achievement"]):
            ba = pd.read_pickle(FILES["branch_achievement"])
        else:
            ba = pd.DataFrame({
                "Sl": bc["Sl"],
                "Branch Name": bc["Branch Name"],
                "Net Members (Ach)": 0.0,
                "Net Borrowers (Ach)": 0.0,
                "Loan Disbursement (Ach)": 0.0,
                "Loan Recovery (Ach)": 0.0,
                "Loan Outstanding (Ach)": 0.0,
                "Savings Balance (Ach)": 0.0,
                "Surplus Income (Ach)": 0.0,
            })
        meta = {}
        if os.path.exists(META_FILE):
            with open(META_FILE, "r", encoding="utf-8") as f:
                meta = json.load(f)
        return bva, mt, ai, bc, ba, meta.get("filename", "Saved Workbook")
    return None, None, None, None, None, None

def delete_all_data():
    for p in list(FILES.values()) + [META_FILE, EXCEL_BACKUP]:
        if os.path.exists(p):
            os.remove(p)

def calculate_range_summary(bva_df, mt_df, ai_df, selected_months):
    """নির্বাচিত যেকোনো মাসের সীমার (যেমন ২, ৫ বা ৬ মাস) জন্য সব KPI-এর তুলনা করে।"""
    rows = []
    for i in range(len(mt_df)):
        kpi = mt_df.loc[i, "KPI"]
        t_vals = [float(mt_df.loc[i, m]) for m in selected_months]
        a_vals = [float(ai_df.loc[i, m]) for m in selected_months]

        if is_stock_kpi(kpi):
            t_nz = [v for v in t_vals if v != 0]
            a_nz = [v for v in a_vals if v != 0]
            period_target = t_nz[-1] if t_nz else 0.0
            period_ach = a_nz[-1] if a_nz else 0.0
        else:
            period_target = sum(t_vals)
            period_ach = sum(a_vals)

        gap = period_target - period_ach
        ach_pct = (period_ach / period_target * 100) if period_target != 0 else 0.0

        rows.append({
            "KPI": kpi,
            "Period Target": period_target,
            "Period Achieved": period_ach,
            "Variance (Ach - Target)": period_ach - period_target,
            "Gap (Target - Ach)": gap,
            "Implementation %": ach_pct,
        })
    return pd.DataFrame(rows)

def format_bd_number(val):
    if abs(val) >= 1e7:
        return f"{val/1e7:.2f} কোটি"
    elif abs(val) >= 1e5:
        return f"{val/1e5:.2f} লক্ষ"
    return f"{val:,.0f}"

# ---------------------------------------------------------
# সাইডবার
# ---------------------------------------------------------
with st.sidebar:
    st.markdown("### 📂 ফাইল ম্যানেজমেন্ট")
    uploaded_file = st.file_uploader("Excel ফাইল আপলোড করুন (.xlsx)", type=["xlsx"])

    if uploaded_file is not None:
        if st.button("💾 ফাইলটি সেভ ও লোড করুন", use_container_width=True, type="primary"):
            with open(EXCEL_BACKUP, "wb") as f:
                f.write(uploaded_file.getbuffer())
            bva_u, mt_u, ai_u, bc_u, ba_u = parse_excel_workbook(uploaded_file)
            save_all_data(bva_u, mt_u, ai_u, bc_u, ba_u, filename=uploaded_file.name)
            st.success("✅ ফাইলটি স্থায়ীভাবে সেভ হয়েছে!")
            st.rerun()

    st.divider()
    bva_saved, mt_saved, ai_saved, bc_saved, ba_saved, saved_name = load_all_data()
    if saved_name:
        st.info(f"📌 **সংরক্ষিত ফাইল:**\n{saved_name}")
        with st.expander("🗑️ ডাটা মুছে ফেলতে চান?"):
            if st.button("❌ সকল তথ্য ডিলিট করুন", type="secondary", use_container_width=True):
                delete_all_data()
                st.rerun()

st.markdown("""
<div class="main-header">
    <h1>📊 খুলশী অঞ্চল বাজেট ও অর্জন ড্যাশবোর্ড (FY 2026–2027)</h1>
    <p>কাস্টম মাস-রেঞ্জ তুলনা (২/৫/৬ মাস), শাখাভিত্তিক টার্গেট-অর্জন এবং আলাদা স্লাইডে গ্রাফ</p>
</div>
""", unsafe_allow_html=True)

if mt_saved is None:
    st.info("👈 শুরু করতে সাইডবার থেকে আপনার Excel ফাইলটি আপলোড করুন।")
    st.stop()

tab_range, tab_branch, tab_edit_t, tab_edit_a, tab_charts = st.tabs([
    "🗓️ কাস্টম মাস-রেঞ্জ তুলনা (সব KPI)",
    "🏢 শাখাভিত্তিক টার্গেট ও অর্জন",
    "🎯 মান্থলি টার্গেট (এডিট)",
    "✍️ অর্জন ইনপুট (এডিট)",
    "📈 গ্রাফিক্যাল স্লাইড (Charts)"
])

# ==================== ট্যাব ১: কাস্টম মাস-রেঞ্জ (সব KPI) ====================
with tab_range:
    st.subheader("🗓️ যেকোনো ২, ৫, ৬ বা একাধিক মাসের বাজেট বাস্তবায়ন তুলনা (সব কম্পোনেন্ট)")

    c1, c2 = st.columns([1, 2])
    with c1:
        start_m = st.selectbox("শুরুর মাস", MONTH_COLS, index=0)
    with c2:
        start_idx = MONTH_COLS.index(start_m)
        end_m = st.selectbox("শেষের মাস", MONTH_COLS[start_idx:], index=min(1, len(MONTH_COLS[start_idx:]) - 1))

    end_idx = MONTH_COLS.index(end_m)
    selected_months = MONTH_COLS[start_idx:end_idx + 1]
    st.caption(f"নির্বাচিত সময়কাল: **{start_m} থেকে {end_m}** (মোট **{len(selected_months)} মাস**)")

    range_df = calculate_range_summary(bva_saved, mt_saved, ai_saved, selected_months)

    def style_pct(val):
        if isinstance(val, (int, float)):
            if val >= 90:
                return "background-color: #d4edda; color: #155724; font-weight: bold;"
            elif val >= 50:
                return "background-color: #fff3cd; color: #856404;"
            else:
                return "background-color: #f8d7da; color: #721c24;"
        return ""

    def style_var(val):
        if isinstance(val, (int, float)):
            if val > 0:
                return "background-color: #d4edda; color: #155724;"
            elif val < 0:
                return "background-color: #f8d7da; color: #721c24;"
        return ""

    styled_range = range_df.style.format({
        "Period Target": "{:,.0f}",
        "Period Achieved": "{:,.0f}",
        "Variance (Ach - Target)": "{:+,.0f}",
        "Gap (Target - Ach)": "{:,.0f}",
        "Implementation %": "{:.1f}%"
    }).map(style_pct, subset=["Implementation %"]).map(style_var, subset=["Variance (Ach - Target)"])

    st.dataframe(styled_range, use_container_width=True, hide_index=True, height=560)

    # ঐচ্ছিক: একক KPI-এর মাসিক ব্রেকডাউন
    with st.expander("🔍 নির্দিষ্ট একটি KPI-এর নির্বাচিত মাসগুলোর বিস্তারিত দেখুন"):
        kpi_pick = st.selectbox("KPI নির্বাচন করুন", mt_saved["KPI"].tolist())
        k_idx = mt_saved[mt_saved["KPI"] == kpi_pick].index[0]
        detail_rows = []
        for m in selected_months:
            t = float(mt_saved.loc[k_idx, m])
            a = float(ai_saved.loc[k_idx, m])
            detail_rows.append({
                "মাস": m,
                "টার্গেট": t,
                "অর্জন": a,
                "পার্থক্য": a - t,
                "বাস্তবায়ন %": (a / t * 100) if t != 0 else 0.0
            })
        st.dataframe(pd.DataFrame(detail_rows).style.format({
            "টার্গেট": "{:,.0f}", "অর্জন": "{:,.0f}", "পার্থক্য": "{:+,.0f}", "বাস্তবায়ন %": "{:.1f}%"
        }), use_container_width=True, hide_index=True)

# ==================== ট্যাব ২: শাখাভিত্তিক টার্গেট ও অর্জন ====================
with tab_branch:
    st.subheader("🏢 শাখা সিলেক্ট করে টার্গেট ও অর্জন দেখুন")
    branches = bc_saved["Branch Name"].tolist()
    selected_branch = st.selectbox("শাখা নির্বাচন করুন:", branches)

    b_row = bc_saved[bc_saved["Branch Name"] == selected_branch].iloc[0]
    a_row = ba_saved[ba_saved["Branch Name"] == selected_branch].iloc[0]

    metrics_map = [
        ("Net Members", "Net Members (Target)", "Net Members (Ach)"),
        ("Net Borrowers", "Net Borrowers (Target)", "Net Borrowers (Ach)"),
        ("Loan Disbursement", "Loan Disbursement (Target)", "Loan Disbursement (Ach)"),
        ("Loan Recovery", "Loan Recovery (Target)", "Loan Recovery (Ach)"),
        ("Loan Outstanding", "Loan Outstanding (Target)", "Loan Outstanding (Ach)"),
        ("Savings Balance", "Savings Balance (Target)", "Savings Balance (Ach)"),
        ("Surplus Income", "Surplus Income (Target)", "Surplus Income (Ach)"),
    ]

    branch_summary = []
    for label, t_col, a_col in metrics_map:
        t_val = float(b_row[t_col])
        a_val = float(a_row[a_col])
        pct = (a_val / t_val * 100) if t_val != 0 else 0.0
        branch_summary.append({
            "সূচক (KPI)": label,
            "বার্ষিক টার্গেট": t_val,
            "বাস্তব অর্জন": a_val,
            "ঘাটতি / বাকি": t_val - a_val,
            "অর্জন %": pct
        })

    st.dataframe(
        pd.DataFrame(branch_summary).style.format({
            "বার্ষিক টার্গেট": "{:,.0f}",
            "বাস্তব অর্জন": "{:,.0f}",
            "ঘাটতি / বাকি": "{:,.0f}",
            "অর্জন %": "{:.1f}%"
        }).map(style_pct, subset=["অর্জন %"]),
        use_container_width=True,
        hide_index=True
    )

    st.markdown("#### ✍️ শাখাভিত্তিক বাস্তব অর্জন এডিট করুন (সব শাখা)")
    edited_ba = st.data_editor(
        ba_saved, use_container_width=True, hide_index=True, disabled=["Sl", "Branch Name"], key="editor_ba"
    )
    if st.button("💾 শাখাভিত্তিক অর্জন সেভ করুন", type="primary"):
        save_all_data(bva_saved, mt_saved, ai_saved, bc_saved, edited_ba, filename=saved_name)
        st.success("✅ শাখাভিত্তিক অর্জন সেভ হয়েছে!")
        st.rerun()

# ==================== ট্যাব ৩ ও ৪: এডিটর ====================
with tab_edit_t:
    edited_mt = st.data_editor(mt_saved, use_container_width=True, hide_index=True, disabled=["Sl", "KPI"], key="ed_mt")
    if st.button("💾 মান্থলি টার্গেট সেভ করুন", type="primary"):
        save_all_data(bva_saved, edited_mt, ai_saved, bc_saved, ba_saved, filename=saved_name)
        st.success("✅ সেভ হয়েছে!")
        st.rerun()

with tab_edit_a:
    edited_ai = st.data_editor(ai_saved, use_container_width=True, hide_index=True, disabled=["Sl", "KPI"], key="ed_ai")
    if st.button("💾 অর্জন সেভ করুন", type="primary"):
        save_all_data(bva_saved, mt_saved, edited_ai, bc_saved, ba_saved, filename=saved_name)
        st.success("✅ সেভ হয়েছে!")
        st.rerun()

# ==================== ট্যাব ৫: আলাদা গ্রাফিক্যাল স্লাইড ====================
with tab_charts:
    slide = st.radio(
        "গ্রাফ স্লাইড নির্বাচন করুন:",
        ["স্লাইড ১: শাখাভিত্তিক টার্গেট বনাম অর্জন", "স্লাইড ২: সব শাখার বাজেট তুলনা"]
    )
    if slide == "স্লাইড ১: শাখাভিত্তিক টার্গেট বনাম অর্জন":
        sel_b = st.selectbox("শাখা বাছাই করুন", bc_saved["Branch Name"].tolist(), key="ch_b")
        br = bc_saved[bc_saved["Branch Name"] == sel_b].iloc[0]
        ar = ba_saved[ba_saved["Branch Name"] == sel_b].iloc[0]
        labels = ["Disbursement", "Recovery", "Outstanding", "Savings", "Surplus"]
        t_vals = [
            br["Loan Disbursement (Target)"], br["Loan Recovery (Target)"],
            br["Loan Outstanding (Target)"], br["Savings Balance (Target)"], br["Surplus Income (Target)"]
        ]
        a_vals = [
            ar["Loan Disbursement (Ach)"], ar["Loan Recovery (Ach)"],
            ar["Loan Outstanding (Ach)"], ar["Savings Balance (Ach)"], ar["Surplus Income (Ach)"]
        ]
        fig = go.Figure()
        fig.add_trace(go.Bar(name="টার্গেট", x=labels, y=t_vals, marker_color="#1b6ca8"))
        fig.add_trace(go.Bar(name="অর্জন", x=labels, y=a_vals, marker_color="#28a745"))
        fig.update_layout(barmode="group", title=f"{sel_b} শাখার টার্গেট বনাম অর্জন", height=460)
        st.plotly_chart(fig, use_container_width=True)
    else:
        col_pick = st.selectbox("সূচক নির্বাচন করুন", bc_saved.columns[2:].tolist())
        fig = px.bar(bc_saved, x="Branch Name", y=col_pick, color="Branch Name", text_auto=".2s", title=f"শাখাভিত্তিক {col_pick}")
        st.plotly_chart(fig, use_container_width=True)
