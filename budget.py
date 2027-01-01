import json
import os
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ---------------------------------------------------------
# ১. পেজ কনফিগারেশন ও স্টাইল
# ---------------------------------------------------------
st.set_page_config(
    page_title="খুলশী অঞ্চল বাজেট ড্যাশবোর্ড (FY 2026-27)",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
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
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------
# ২. ধ্রুবক ও স্থায়ী স্টোরেজ কনফিগারেশন
# ---------------------------------------------------------
REGION_OPTION = "খুলশী অঞ্চল (সকল শাখা)"

DATA_DIR = "saved_khulshi_data"
os.makedirs(DATA_DIR, exist_ok=True)

META_FILE = os.path.join(DATA_DIR, "meta.json")
EXCEL_BACKUP = os.path.join(DATA_DIR, "uploaded_workbook.xlsx")

FILES = {
    "budget_vs_ach": os.path.join(DATA_DIR, "budget_vs_ach.pkl"),
    "monthly_target": os.path.join(DATA_DIR, "monthly_target.pkl"),
    "achievement_input": os.path.join(DATA_DIR, "achievement_input.pkl"),
    "branch_comparison": os.path.join(DATA_DIR, "branch_comparison.pkl"),
    "branch_monthly_ach": os.path.join(DATA_DIR, "branch_monthly_ach.pkl"),
}

MONTH_COLS = [
    "Jul-26", "Aug-26", "Sep-26", "Oct-26", "Nov-26", "Dec-26",
    "Jan-27", "Feb-27", "Mar-27", "Apr-27", "May-27", "Jun-27",
]

STOCK_KPIS_KEYWORDS = [
    "Active Branches", "Net Samity", "Net Members", "Net Borrowers",
    "Loan Outstanding", "Savings Balance", "Savings Used",
]

BRANCH_KPI_LIST = [
    "Net Members", "Net Borrowers", "Loan Disbursement",
    "Loan Recovery", "Loan Outstanding", "Savings Balance", "Surplus Income",
]

BRANCH_TARGET_COL_MAP = {
    "Net Members": "Net Members (Target)",
    "Net Borrowers": "Net Borrowers (Target)",
    "Loan Disbursement": "Loan Disbursement (Target)",
    "Loan Recovery": "Loan Recovery (Target)",
    "Loan Outstanding": "Loan Outstanding (Target)",
    "Savings Balance": "Savings Balance (Target)",
    "Surplus Income": "Surplus Income (Target)",
}

# ---------------------------------------------------------
# ৩. হেল্পার ও ডাটা প্রসেসিং ফাংশন
# ---------------------------------------------------------
def is_stock_kpi(kpi_name: str) -> bool:
    name = str(kpi_name)
    return any(k.lower() in name.lower() for k in STOCK_KPIS_KEYWORDS)

def format_bd_number(val: float) -> str:
    if abs(val) >= 1e7:
        return f"{val / 1e7:.2f} কোটি"
    if abs(val) >= 1e5:
        return f"{val / 1e5:.2f} লক্ষ"
    return f"{val:,.0f}"

def create_empty_branch_monthly(branches: list[str]) -> pd.DataFrame:
    rows = []
    for branch in branches:
        for kpi in BRANCH_KPI_LIST:
            row = {"Branch Name": branch, "KPI": kpi}
            for m in MONTH_COLS:
                row[m] = 0.0
            rows.append(row)
    return pd.DataFrame(rows)

def parse_excel_workbook(file_obj):
    xls = pd.ExcelFile(file_obj)

    bva_raw = pd.read_excel(xls, sheet_name="Budget vs Achievement", header=None)
    bva = bva_raw.iloc[3:18, 0:10].copy()
    bva.columns = [
        "Sl", "KPI", "Base (Jun-26)", "Annual Target", "Total Achieved",
        "Achievement %", "Remaining / Gap", "Status", "Target Growth %", "Actual Growth %",
    ]
    bva = bva.reset_index(drop=True)
    for col in [
        "Base (Jun-26)", "Annual Target", "Total Achieved",
        "Achievement %", "Remaining / Gap", "Target Growth %", "Actual Growth %",
    ]:
        bva[col] = pd.to_numeric(bva[col], errors="coerce").fillna(0.0)

    mt_raw = pd.read_excel(xls, sheet_name="Monthly Target", header=None)
    mt = mt_raw.iloc[3:18, 0:14].copy()
    mt.columns = ["Sl", "KPI"] + MONTH_COLS
    mt = mt.reset_index(drop=True)
    for col in MONTH_COLS:
        mt[col] = pd.to_numeric(mt[col], errors="coerce").fillna(0.0)

    ai_raw = pd.read_excel(xls, sheet_name="Achievement Input", header=None)
    ai = ai_raw.iloc[4:19, 0:14].copy()
    ai.columns = ["Sl", "KPI"] + MONTH_COLS
    ai = ai.reset_index(drop=True)
    for col in MONTH_COLS:
        ai[col] = pd.to_numeric(ai[col], errors="coerce").fillna(0.0)

    bc_raw = pd.read_excel(xls, sheet_name="Branch Comparison", header=None)
    bc = bc_raw.iloc[3:9, 0:9].copy()
    bc.columns = [
        "Sl", "Branch Name", "Net Members (Target)", "Net Borrowers (Target)",
        "Loan Disbursement (Target)", "Loan Recovery (Target)",
        "Loan Outstanding (Target)", "Savings Balance (Target)", "Surplus Income (Target)",
    ]
    bc = bc.reset_index(drop=True)
    for col in bc.columns[2:]:
        bc[col] = pd.to_numeric(bc[col], errors="coerce").fillna(0.0)

    branches = bc["Branch Name"].dropna().tolist()
    bma = create_empty_branch_monthly(branches)
    return bva, mt, ai, bc, bma

def save_all_data(bva, mt, ai, bc, bma, filename="Khulshi Region Budget Dashboard 26-27.xlsx"):
    bva.to_pickle(FILES["budget_vs_ach"])
    mt.to_pickle(FILES["monthly_target"])
    ai.to_pickle(FILES["achievement_input"])
    bc.to_pickle(FILES["branch_comparison"])
    bma.to_pickle(FILES["branch_monthly_ach"])
    with open(META_FILE, "w", encoding="utf-8") as f:
        json.dump({"filename": filename}, f, ensure_ascii=False)

def load_all_data():
    required = ["budget_vs_ach", "monthly_target", "achievement_input", "branch_comparison"]
    if not all(os.path.exists(FILES[k]) for k in required):
        return None, None, None, None, None, None

    bva = pd.read_pickle(FILES["budget_vs_ach"])
    mt = pd.read_pickle(FILES["monthly_target"])
    ai = pd.read_pickle(FILES["achievement_input"])
    bc = pd.read_pickle(FILES["branch_comparison"])

    branches = bc["Branch Name"].dropna().tolist()
    if os.path.exists(FILES["branch_monthly_ach"]):
        bma = pd.read_pickle(FILES["branch_monthly_ach"])
    else:
        bma = create_empty_branch_monthly(branches)

    filename = "Saved Workbook"
    if os.path.exists(META_FILE):
        with open(META_FILE, "r", encoding="utf-8") as f:
            filename = json.load(f).get("filename", filename)

    return bva, mt, ai, bc, bma, filename

def delete_all_data():
    for path in list(FILES.values()) + [META_FILE, EXCEL_BACKUP]:
        if os.path.exists(path):
            os.remove(path)

def aggregate_branch_monthly_to_region(ai_df: pd.DataFrame, bma_df: pd.DataFrame) -> pd.DataFrame:
    updated_ai = ai_df.copy()
    for idx, row in updated_ai.iterrows():
        kpi_name = str(row["KPI"])
        matched_key = next((k for k in BRANCH_KPI_LIST if k.lower() in kpi_name.lower()), None)
        if not matched_key:
            continue

        sub = bma_df[bma_df["KPI"] == matched_key]
        if sub.empty:
            continue

        for m in MONTH_COLS:
            vals = pd.to_numeric(sub[m], errors="coerce").fillna(0.0)
            if vals.sum() > 0:
                updated_ai.loc[idx, m] = vals.max() if is_stock_kpi(matched_key) else vals.sum()
    return updated_ai

def summarize_values(vals: list[float], kpi_name: str) -> float:
    if is_stock_kpi(kpi_name):
        nz = [v for v in vals if v != 0]
        return nz[-1] if nz else 0.0
    return sum(vals)

def calculate_summary(bva_df, mt_df, ai_df) -> pd.DataFrame:
    rows = []
    for i in range(len(mt_df)):
        sl = mt_df.loc[i, "Sl"]
        kpi = mt_df.loc[i, "KPI"]
        base_val = float(bva_df.loc[i, "Base (Jun-26)"]) if i < len(bva_df) else 0.0

        t_vals = [float(mt_df.loc[i, m]) for m in MONTH_COLS]
        a_vals = [float(ai_df.loc[i, m]) for m in MONTH_COLS]

        annual_target = summarize_values(t_vals, kpi)
        total_achieved = summarize_values(a_vals, kpi)

        ach_pct = (total_achieved / annual_target * 100) if annual_target != 0 else 0.0
        target_growth = ((annual_target - base_val) / base_val * 100) if base_val != 0 else 0.0
        actual_growth = ((total_achieved - base_val) / base_val * 100) if base_val != 0 else 0.0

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
            "Remaining / Gap": annual_target - total_achieved,
            "Status": status,
            "Target Growth %": target_growth,
            "Actual Growth %": actual_growth,
        })
    return pd.DataFrame(rows)

def calculate_range_summary(mt_df, ai_df, selected_months: list[str]) -> pd.DataFrame:
    rows = []
    for i in range(len(mt_df)):
        kpi = mt_df.loc[i, "KPI"]
        t_vals = [float(mt_df.loc[i, m]) for m in selected_months]
        a_vals = [float(ai_df.loc[i, m]) for m in selected_months]

        period_target = summarize_values(t_vals, kpi)
        period_ach = summarize_values(a_vals, kpi)
        ach_pct = (period_ach / period_target * 100) if period_target != 0 else 0.0

        rows.append({
            "KPI": kpi,
            "Period Target": period_target,
            "Period Achieved": period_ach,
            "Variance (Ach - Target)": period_ach - period_target,
            "Gap (Target - Ach)": period_target - period_ach,
            "Implementation %": ach_pct,
        })
    return pd.DataFrame(rows)

def style_pct(val):
    if isinstance(val, (int, float)):
        if val >= 90:
            return "background-color: #d4edda; color: #155724; font-weight: bold;"
        if val >= 50:
            return "background-color: #fff3cd; color: #856404;"
        return "background-color: #f8d7da; color: #721c24;"
    return ""

def style_variance(val):
    if isinstance(val, (int, float)):
        if val > 0:
            return "background-color: #d4edda; color: #155724;"
        if val < 0:
            return "background-color: #f8d7da; color: #721c24;"
    return ""

# ---------------------------------------------------------
# ৪. সাইডবার: ফাইল আপলোড, স্থায়ী সেভ ও ডিলিট
# ---------------------------------------------------------
with st.sidebar:
    st.markdown("### 📂 ফাইল ম্যানেজমেন্ট")
    uploaded_file = st.file_uploader("Excel ফাইল আপলোড করুন (.xlsx)", type=["xlsx"])

    if uploaded_file is not None and st.button("💾 ফাইলটি সেভ ও লোড করুন", use_container_width=True, type="primary"):
        try:
            with open(EXCEL_BACKUP, "wb") as f:
                f.write(uploaded_file.getbuffer())
            bva_u, mt_u, ai_u, bc_u, bma_u = parse_excel_workbook(uploaded_file)
            save_all_data(bva_u, mt_u, ai_u, bc_u, bma_u, filename=uploaded_file.name)
            st.success("✅ ফাইলটি স্থায়ীভাবে সেভ হয়েছে!")
            st.rerun()
        except Exception as exc:
            st.error(f"ফাইল পড়তে সমস্যা হয়েছে: {exc}")

    st.divider()
    bva_saved, mt_saved, ai_saved, bc_saved, bma_saved, saved_name = load_all_data()

    if saved_name:
        st.info(f"📌 **সংরক্ষিত ফাইল:**\n{saved_name}\n\n*(ডিলিট না করা পর্যন্ত তথ্য মুছবে না)*")
        with st.expander("🗑️ ডাটা মুছে ফেলতে চান?"):
            st.warning("এতে ওয়েবসাইটে সেভ থাকা সব তথ্য স্থায়ীভাবে মুছে যাবে।")
            if st.button("❌ সকল তথ্য ডিলিট করুন", type="secondary", use_container_width=True):
                delete_all_data()
                st.success("সকল তথ্য মুছে ফেলা হয়েছে।")
                st.rerun()
    else:
        st.warning("কোনো ফাইল সেভ নেই। উপরে Excel ফাইল আপলোড করুন।")

# ---------------------------------------------------------
# ৫. হেডার ও গার্ড
# ---------------------------------------------------------
st.markdown(
    """
    <div class="main-header">
        <h1>📊 খুলশী অঞ্চল বাজেট ও অর্জন ড্যাশবোর্ড (FY 2026–2027)</h1>
        <p>আঞ্চলিক ও শাখাভিত্তিক লক্ষ্যমাত্রা, মাসিক অর্জন এডিটিং, কাস্টম মাস-রেঞ্জ তুলনা ও আলাদা স্লাইডে গ্রাফ</p>
    </div>
    """,
    unsafe_allow_html=True,
)

if mt_saved is None:
    st.info("👈 শুরু করতে সাইডবার থেকে **Khulshi Region Budget Dashboard 26-27.xlsx** ফাইলটি আপলোড করুন।")
    st.stop()

summary_df = calculate_summary(bva_saved, mt_saved, ai_saved)
branches = bc_saved["Branch Name"].dropna().tolist()

# ---------------------------------------------------------
# ৬. প্রধান ট্যাবসমূহ
# ---------------------------------------------------------
tab_exec, tab_range, tab_branch, tab_edit_t, tab_edit_a, tab_charts = st.tabs([
    "🏠 আঞ্চলিক সামারি",
    "🗓️ কাস্টম মাস-রেঞ্জ তুলনা",
    "🏢 অঞ্চল ও শাখাভিত্তিক অর্জন",
    "🎯 মান্থলি টার্গেট (এডিট)",
    "✍️ আঞ্চলিক অর্জন (এডিট)",
    "📈 গ্রাফিক্যাল স্লাইড (Charts)",
])

# --- ট্যাব ১: Executive Summary ---
with tab_exec:
    st.subheader("মূল KPI হাইলাইটস (FY 2026–27)")
    highlights = [
        ("Loan Disbursement", "ঋণ বিতরণ"),
        ("Loan Recovery", "ঋণ আদায়"),
        ("Loan Outstanding", "ঋণ স্থিতি"),
        ("Surplus Income", "উদ্বৃত্ত আয়"),
    ]
    cols = st.columns(4)
    for idx, (key_word, label) in enumerate(highlights):
        matched = summary_df[summary_df["KPI"].str.contains(key_word, case=False, na=False)]
        if not matched.empty:
            r = matched.iloc[0]
            with cols[idx]:
                st.markdown(
                    f"""
                    <div class="kpi-card">
                        <div class="kpi-title">{label}</div>
                        <div class="kpi-value">{format_bd_number(r['Total Achieved'])}</div>
                        <div class="kpi-sub">টার্গেট: {format_bd_number(r['Annual Target'])} | অর্জন: <b>{r['Achievement %']:.1f}%</b></div>
                        <div class="kpi-sub">ঘাটতি: {format_bd_number(r['Remaining / Gap'])} | {r['Status']}</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

    st.markdown("### বাজেট বনাম অর্জন ও ঘাটতি বিশ্লেষণ")
    styled_summary = summary_df.style.format({
        "Base (Jun-26)": "{:,.0f}",
        "Annual Target": "{:,.0f}",
        "Total Achieved": "{:,.0f}",
        "Achievement %": "{:.1f}%",
        "Remaining / Gap": "{:,.0f}",
        "Target Growth %": "{:.1f}%",
        "Actual Growth %": "{:.1f}%",
    }).map(style_pct, subset=["Achievement %"])
    st.dataframe(styled_summary, use_container_width=True, hide_index=True, height=540)

# --- ট্যাব ২: কাস্টম মাস-রেঞ্জ তুলনা ---
with tab_range:
    st.subheader("🗓️ যেকোনো ২, ৫, ৬ বা একাধিক মাসের বাজেট বাস্তবায়ন তুলনা")
    c1, c2 = st.columns(2)
    with c1:
        start_m = st.selectbox("শুরুর মাস", MONTH_COLS, index=0)
    with c2:
        start_idx = MONTH_COLS.index(start_m)
        end_m = st.selectbox("শেষের মাস", MONTH_COLS[start_idx:], index=min(1, len(MONTH_COLS[start_idx:]) - 1))

    end_idx = MONTH_COLS.index(end_m)
    selected_months = MONTH_COLS[start_idx : end_idx + 1]
    st.caption(f"নির্বাচিত সময়কাল: **{start_m} থেকে {end_m}** (মোট **{len(selected_months)} মাস**)")

    range_df = calculate_range_summary(mt_saved, ai_saved, selected_months)
    styled_range = (
        range_df.style.format({
            "Period Target": "{:,.0f}",
            "Period Achieved": "{:,.0f}",
            "Variance (Ach - Target)": "{:+,.0f}",
            "Gap (Target - Ach)": "{:,.0f}",
            "Implementation %": "{:.1f}%",
        })
        .map(style_pct, subset=["Implementation %"])
        .map(style_variance, subset=["Variance (Ach - Target)"])
    )
    st.dataframe(styled_range, use_container_width=True, hide_index=True, height=520)

    with st.expander("🔍 একক KPI-এর নির্বাচিত মাসগুলোর বিস্তারিত"):
        kpi_pick = st.selectbox("KPI নির্বাচন করুন", mt_saved["KPI"].tolist())
        k_idx = mt_saved[mt_saved["KPI"] == kpi_pick].index[0]
        detail_rows = []
        for m in selected_months:
            t_val = float(mt_saved.loc[k_idx, m])
            a_val = float(ai_saved.loc[k_idx, m])
            detail_rows.append({
                "মাস": m,
                "টার্গেট": t_val,
                "অর্জন": a_val,
                "পার্থক্য": a_val - t_val,
                "বাস্তবায়ন %": (a_val / t_val * 100) if t_val != 0 else 0.0,
            })
        st.dataframe(
            pd.DataFrame(detail_rows).style.format({
                "টার্গেট": "{:,.0f}", "অর্জন": "{:,.0f}", "পার্থক্য": "{:+,.0f}", "বাস্তবায়ন %": "{:.1f}%",
            }),
            use_container_width=True,
            hide_index=True,
        )

# --- ট্যাব ৩: অঞ্চল ও শাখাভিত্তিক অর্জন ও মাসিক এন্ট্রি ---
with tab_branch:
    st.subheader("🏢 অঞ্চল ও শাখাভিত্তিক টার্গেট, অর্জন ও মাসিক এন্ট্রি")
    selected_view = st.selectbox(
        "অঞ্চল অথবা শাখা নির্বাচন করুন:",
        [REGION_OPTION] + branches,
        key="branch_view_sel",
    )

    if selected_view == REGION_OPTION:
        st.info("📌 বর্তমানে **খুলশী অঞ্চলের সকল শাখার সমন্বিত (মোট)** টার্গেট ও অর্জন দেখানো হচ্ছে।")

        region_rows = []
        monthly_breakdown = []
        for kpi in BRANCH_KPI_LIST:
            t_col = BRANCH_TARGET_COL_MAP[kpi]
            total_target = float(bc_saved[t_col].sum())

            sub_kpi = bma_saved[bma_saved["KPI"] == kpi]
            month_sums = [
                float(pd.to_numeric(sub_kpi[m], errors="coerce").fillna(0.0).sum()) if not sub_kpi.empty else 0.0
                for m in MONTH_COLS
            ]
            ach_val = summarize_values(month_sums, kpi)
            pct = (ach_val / total_target * 100) if total_target != 0 else 0.0

            region_rows.append({
                "সূচক (KPI)": kpi,
                "আঞ্চলিক টার্গেট (মোট)": total_target,
                "এ পর্যন্ত অর্জন (মোট)": ach_val,
                "ঘাটতি / বাকি": total_target - ach_val,
                "অর্জন %": pct,
            })

            m_row = {"KPI": kpi}
            for m, val in zip(MONTH_COLS, month_sums):
                m_row[m] = val
            monthly_breakdown.append(m_row)

        st.dataframe(
            pd.DataFrame(region_rows)
            .style.format({
                "আঞ্চলিক টার্গেট (মোট)": "{:,.0f}",
                "এ পর্যন্ত অর্জন (মোট)": "{:,.0f}",
                "ঘাটতি / বাকি": "{:,.0f}",
                "অর্জন %": "{:.1f}%",
            })
            .map(style_pct, subset=["অর্জন %"]),
            use_container_width=True,
            hide_index=True,
        )

        with st.expander("📅 খুলশী অঞ্চলের মাসভিত্তিক মোট অর্জন (সকল শাখার যোগফল)"):
            st.dataframe(
                pd.DataFrame(monthly_breakdown).style.format({m: "{:,.0f}" for m in MONTH_COLS}),
                use_container_width=True,
                hide_index=True,
            )

        st.caption("💡 মাসিক অর্জন এডিট করতে উপরের ড্রপডাউন থেকে যেকোনো একটি শাখা নির্বাচন করুন।")

    else:
        b_target_row = bc_saved[bc_saved["Branch Name"] == selected_view].iloc[0]
        sub_bma = bma_saved[bma_saved["Branch Name"] == selected_view].copy().reset_index(drop=True)

        branch_rows = []
        for kpi in BRANCH_KPI_LIST:
            row_match = sub_bma[sub_bma["KPI"] == kpi]
            vals = [float(row_match.iloc[0][m]) for m in MONTH_COLS] if not row_match.empty else [0.0] * len(MONTH_COLS)
            ach_val = summarize_values(vals, kpi)

            t_col = BRANCH_TARGET_COL_MAP[kpi]
            target_val = float(b_target_row[t_col])
            pct = (ach_val / target_val * 100) if target_val != 0 else 0.0

            branch_rows.append({
                "সূচক (KPI)": kpi,
                "বার্ষিক টার্গেট": target_val,
                "এ পর্যন্ত অর্জন": ach_val,
                "ঘাটতি / বাকি": target_val - ach_val,
                "অর্জন %": pct,
            })

        st.dataframe(
            pd.DataFrame(branch_rows)
            .style.format({
                "বার্ষিক টার্গেট": "{:,.0f}",
                "এ পর্যন্ত অর্জন": "{:,.0f}",
                "ঘাটতি / বাকি": "{:,.0f}",
                "অর্জন %": "{:.1f}%",
            })
            .map(style_pct, subset=["অর্জন %"]),
            use_container_width=True,
            hide_index=True,
        )

        st.markdown(f"#### ✍️ {selected_view} শাখার মাসিক অর্জন এডিট করুন (Jul-26 – Jun-27)")
        edited_sub = st.data_editor(
            sub_bma.drop(columns=["Branch Name"]),
            use_container_width=True,
            hide_index=True,
            disabled=["KPI"],
            key=f"editor_bma_{selected_view}",
            height=310,
        )

        sync_region = st.checkbox("সেভ করার সময় আঞ্চলিক অর্জন (Achievement Input) স্বয়ংক্রিয়ভাবে আপডেট করুন", value=True)
        if st.button(f"💾 {selected_view}-এর মাসিক অর্জন সেভ করুন", type="primary"):
            edited_sub_full = edited_sub.copy()
            edited_sub_full.insert(0, "Branch Name", selected_view)
            other_branches = bma_saved[bma_saved["Branch Name"] != selected_view]
            updated_bma = pd.concat([other_branches, edited_sub_full], ignore_index=True)

            updated_ai = (
                aggregate_branch_monthly_to_region(ai_saved, updated_bma)
                if sync_region
                else ai_saved
            )
            save_all_data(bva_saved, mt_saved, updated_ai, bc_saved, updated_bma, filename=saved_name)
            st.success(f"✅ {selected_view} শাখার অর্জন সেভ হয়েছে!")
            st.rerun()

# --- ট্যাব ৪: মান্থলি টার্গেট এডিট ---
with tab_edit_t:
    st.subheader("🎯 মাসিক বাজেট টার্গেট এডিট করুন")
    edited_mt = st.data_editor(mt_saved, use_container_width=True, hide_index=True, disabled=["Sl", "KPI"], key="ed_mt", height=540)
    if st.button("💾 মান্থলি টার্গেট সেভ করুন", type="primary"):
        save_all_data(bva_saved, edited_mt, ai_saved, bc_saved, bma_saved, filename=saved_name)
        st.success("✅ মান্থলি টার্গেট সেভ হয়েছে!")
        st.rerun()

# --- ট্যাব ৫: আঞ্চলিক অর্জন এডিট ---
with tab_edit_a:
    st.subheader("✍️ আঞ্চলিক মাসিক অর্জন এডিট করুন")
    edited_ai = st.data_editor(ai_saved, use_container_width=True, hide_index=True, disabled=["Sl", "KPI"], key="ed_ai", height=540)
    if st.button("💾 আঞ্চলিক অর্জন সেভ করুন", type="primary"):
        save_all_data(bva_saved, mt_saved, edited_ai, bc_saved, bma_saved, filename=saved_name)
        st.success("✅ আঞ্চলিক অর্জন সেভ হয়েছে!")
        st.rerun()

# --- ট্যাব ৬: গ্রাফিক্যাল স্লাইড ---
with tab_charts:
    st.subheader("📈 গ্রাফিক্যাল স্লাইড ও ভিজ্যুয়াল রিপোর্ট")
    slide = st.radio(
        "স্লাইড নির্বাচন করুন:",
        [
            "স্লাইড ১: আঞ্চলিক অর্জন (%)",
            "স্লাইড ২: মাসিক টার্গেট বনাম অর্জন ট্রেন্ড",
            "স্লাইড ৩: শাখাভিত্তিক বাজেট তুলনা",
        ],
        horizontal=True,
    )

    if slide == "স্লাইড ১: আঞ্চলিক অর্জন (%)":
        fig = px.bar(
            summary_df,
            x="Achievement %",
            y="KPI",
            orientation="h",
            text=summary_df["Achievement %"].apply(lambda x: f"{x:.1f}%"),
            color="Achievement %",
            color_continuous_scale=["#d9534f", "#f0ad4e", "#5cb85c"],
            title="KPI ভিত্তিক বার্ষিক লক্ষ্যমাত্রা অর্জনের শতকরা হার (%)",
        )
        fig.update_layout(height=580, yaxis=dict(autorange="reversed"))
        st.plotly_chart(fig, use_container_width=True)

    elif slide == "স্লাইড ২: মাসিক টার্গেট বনাম অর্জন ট্রেন্ড":
        sel_kpi = st.selectbox("KPI বাছাই করুন", mt_saved["KPI"].tolist(), key="chart_kpi_pick")
        k_idx = mt_saved[mt_saved["KPI"] == sel_kpi].index[0]
        fig = go.Figure()
        fig.add_trace(go.Bar(x=MONTH_COLS, y=[mt_saved.loc[k_idx, m] for m in MONTH_COLS], name="টার্গেট", marker_color="#1b6ca8"))
        fig.add_trace(
            go.Scatter(
                x=MONTH_COLS,
                y=[ai_saved.loc[k_idx, m] for m in MONTH_COLS],
                name="অর্জন",
                mode="lines+markers",
                line=dict(color="#28a745", width=3),
            )
        )
        fig.update_layout(title=f"মাসিক টার্গেট বনাম অর্জন: {sel_kpi}", height=480)
        st.plotly_chart(fig, use_container_width=True)

    else:
        metric_col = st.selectbox("তুলনার বিষয় নির্বাচন করুন", bc_saved.columns[2:].tolist())
        fig = px.bar(bc_saved, x="Branch Name", y=metric_col, color="Branch Name", text_auto=".2s", title=f"শাখাভিত্তিক {metric_col}")
        fig.update_layout(height=480, showlegend=False)
        st.plotly_chart(fig, use_container_width=True)
