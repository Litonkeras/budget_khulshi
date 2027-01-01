import json
from pathlib import Path
import numpy as np
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Khulshi Region Budget Dashboard",
    page_icon="📊",
    layout="wide",
)

STORAGE_DIR = Path("data")
STORAGE_DIR.mkdir(exist_ok=True)
STATE_FILE = STORAGE_DIR / "region_budget_state.json"
EDIT_FILE = STORAGE_DIR / "manual_targets_actuals.json"

TARGET_SHEETS = [
    "Khulshi Region",
    "Bayzid Bostami Br",
    "Khulshi Br",
    "Chandogao Br",
    "Madarbari Br",
    "Shantirhat",
    "Bondartila Br",
]

MONTH_COLS = [
    (3, "Jul-25"), (4, "Aug-25"), (5, "Sep-25"), (6, "Oct-25"),
    (7, "Nov-25"), (8, "Dec-25"), (9, "Jan-26"), (10, "Feb-26"),
    (11, "Mar-26"), (12, "Apr-26"), (13, "May-26"), (14, "Jun-26"),
]

# খুলশী অঞ্চলের প্রথম ধাপের (R6-R26) মূল লাইন-আইটেম ম্যাপিং
STAGE_1_ROWS = {
    6: "শাখার সংখ্যা",
    7: "নীট সমিতির সংখ্যা",
    8: "নীট সদস্য সংখ্যা",
    9: "নীট ঋণগ্রহীতা",
    10: "(ক) ঋণ বিতরণ",
    11: "(L) ঋণ আদায়",
    12: "ঋণ স্থিতি",
    13: "সঞ্চয় আদায়",
    14: "সঞ্চয় ফেরত",
    15: "সঞ্চয় স্থিতি",
    18: "মোট আয়",
    19: "মোট ব্যয়",
    20: "উদ্বৃত্ত আয়",
    24: "তহবিল চাহিদা (A)",
}


def _to_float(val):
    if val is None or val == "":
        return 0.0
    try:
        v = float(val)
        return 0.0 if (np.isnan(v) or np.isinf(v)) else v
    except Exception:
        return 0.0


def parse_excel_bytes(file_bytes: bytes) -> dict:
    from io import BytesIO
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
    parsed = {}
    for sheet in TARGET_SHEETS:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        rows_data = {}
        for r in range(6, 491):
            label = ws.cell(r, 1).value
            lbl_str = str(label).strip() if label is not None else f"Row {r}"
            months = {m_name: _to_float(ws.cell(r, c_idx).value) for c_idx, m_name in MONTH_COLS}
            months["Base_Jun25"] = _to_float(ws.cell(r, 2).value)
            months["Year_Total"] = _to_float(ws.cell(r, 15).value)
            rows_data[str(r)] = {"label": lbl_str, "values": months}
        parsed[sheet] = rows_data
    return parsed


def load_persisted_state() -> dict:
    if STATE_FILE.exists():
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    default_path = Path("Khulshi Region Budget 2026-2027 - Copy.xlsx")
    if default_path.exists():
        state = parse_excel_bytes(default_path.read_bytes())
        STATE_FILE.write_text(json.dumps(state, ensure_ascii=False), encoding="utf-8")
        return state
    return {}


def load_edits() -> dict:
    if EDIT_FILE.exists():
        return json.loads(EDIT_FILE.read_text(encoding="utf-8"))
    return {}


def save_edits(edits: dict):
    EDIT_FILE.write_text(json.dumps(edits, ensure_ascii=False, indent=2), encoding="utf-8")


def style_variance(val):
    if pd.isna(val):
        return ""
    if val > 0:
        return "background-color: #dcfce7; color: #166534; font-weight: 600;"
    if val < 0:
        return "background-color: #fee2e2; color: #991b1b; font-weight: 600;"
    return ""


def ai_insight_summary(df_m: pd.DataFrame, entity_name: str, metric_name: str) -> list[str]:
    notes = []
    if df_m.empty:
        return notes
    ach_rates = df_m["Achievement %"].replace([np.inf, -np.inf], np.nan).dropna()
    if not ach_rates.empty:
        best_m = df_m.loc[ach_rates.idxmax(), "Month"]
        worst_m = df_m.loc[ach_rates.idxmin(), "Month"]
        notes.append(f"**সেরা মাস:** {best_m} ({ach_rates.max():.1f}% অর্জন)")
        notes.append(f"**সতর্কতা/নিম্ন মাস:** {worst_m} ({ach_rates.min():.1f}% অর্জন)")

    mom = df_m["MoM Growth %"].dropna()
    if len(mom) >= 2:
        try:
            from sklearn.linear_model import LinearRegression
            X = np.arange(len(df_m)).reshape(-1, 1)
            y = df_m["Actual"].values
            model = LinearRegression().fit(X, y)
            slope = model.coef_[0]
            trend = "ঊর্ধ্বমুখী (Positive)" if slope > 0 else "নিম্নমুখী (Negative)"
            notes.append(f"**AI ট্রেন্ড বিশ্লেষণ ({entity_name} - {metric_name}):** সামগ্রিক ধারা {trend}।")
        except Exception:
            avg_mom = mom.mean()
            notes.append(f"**গড় MoM গ্রোথ:** {avg_mom:.2f}%")
    return notes


# --- Sidebar: Upload & Persistence Controls ---
st.sidebar.title("⚙️ নিয়ন্ত্রণ ও ডাটা স্টোরেজ")
state = load_persisted_state()
edits = load_edits()

uploaded = st.sidebar.file_uploader(
    "নতুন বাজেট এক্সেল (.xlsx) আপলোড করুন",
    type=["xlsx"],
    help="আপলোড করলে স্থায়ীভাবে সংরক্ষিত হবে; আপনি ডিলিট না করা পর্যন্ত মুছবে না।",
)
if uploaded is not None:
    if st.sidebar.button("আপলোডকৃত ফাইল স্থায়ীভাবে সেভ করুন", type="primary"):
        new_state = parse_excel_bytes(uploaded.getvalue())
        if new_state:
            STATE_FILE.write_text(json.dumps(new_state, ensure_ascii=False), encoding="utf-8")
            state = new_state
            st.sidebar.success("ফাইল সফলভাবে সংরক্ষিত হয়েছে!")
            st.rerun()
        else:
            st.sidebar.error("প্রয়োজনীয় শিটগুলো (Khulshi Region ও ৬টি শাখা) পাওয়া যায়নি।")

with st.sidebar.expander("🗑️ ডাটা রিসেট (শুধুমাত্র ম্যানুয়াল)"):
    confirm_del = st.checkbox("আমি নিশ্চিত, সংরক্ষিত ডাটা মুছে ফেলতে চাই")
    if st.button("সংরক্ষিত ডাটা ডিলিট করুন", disabled=not confirm_del):
        if STATE_FILE.exists():
            STATE_FILE.unlink()
        if EDIT_FILE.exists():
            EDIT_FILE.unlink()
        st.sidebar.warning("ডাটা মুছে ফেলা হয়েছে।")
        st.rerun()

if not state:
    st.info("শুরু করতে বাম পাশ থেকে **Khulshi Region Budget** এক্সেল ফাইলটি আপলোড করুন।")
    st.stop()

available_entities = [s for s in TARGET_SHEETS if s in state]
selected_entity = st.selectbox("অঞ্চল বা শাখা নির্বাচন করুন", available_entities, index=0)

metric_row_choice = st.selectbox(
    "তুলনা ও এডিটের জন্য মূল সূচক নির্বাচন করুন",
    options=list(STAGE_1_ROWS.keys()),
    index=4,  # (ক) ঋণ বিতরণ
    format_func=lambda r: f"R{r} — {STAGE_1_ROWS[r]}",
)

# --- Stage 1: Khulshi Region Opening Overview ---
st.markdown("## 🏛️ খুলশী অঞ্চলের প্রথম ধাপ (Stage 1 Overview)")
kr_rows = state.get("Khulshi Region", {})
kpi_cols = st.columns(4)
key_rows = [8, 9, 10, 11]
for idx, r_id in enumerate(key_rows):
    item = kr_rows.get(str(r_id), {})
    vals = item.get("values", {})
    yt = vals.get("Year_Total", 0.0)
    base = vals.get("Base_Jun25", 0.0)
    delta = yt - base
    kpi_cols[idx].metric(
        label=STAGE_1_ROWS.get(r_id, f"Row {r_id}"),
        value=f"{yt:,.0f}",
        delta=f"{delta:+,.0f} vs Jun-25",
    )

# --- Build Monthly Target vs Actual Table (with mobile/desktop edits) ---
entity_rows = state[selected_entity]
row_key = str(metric_row_choice)
base_values = entity_rows.get(row_key, {}).get("values", {})

entity_edits = edits.get(selected_entity, {}).get(row_key, {})

records = []
prev_actual = None
for _, m_name in MONTH_COLS:
    default_val = _to_float(base_values.get(m_name, 0.0))
    m_edit = entity_edits.get(m_name, {})
    target_val = _to_float(m_edit.get("target", default_val))
    actual_val = _to_float(m_edit.get("actual", default_val))

    variance = actual_val - target_val
    ach_pct = (actual_val / target_val * 100.0) if target_val else 0.0
    mom_pct = ((actual_val - prev_actual) / abs(prev_actual) * 100.0) if (prev_actual not in (None, 0)) else np.nan
    prev_actual = actual_val

    records.append({
        "Month": m_name,
        "Target": target_val,
        "Actual": actual_val,
        "Variance": variance,
        "Achievement %": round(ach_pct, 2),
        "MoM Growth %": round(mom_pct, 2) if pd.notna(mom_pct) else np.nan,
    })

df_monthly = pd.DataFrame(records)

tab1, tab2, tab3 = st.tabs([
    "✏️ মাসিক টার্গেট ও অর্জন (এডিটেবল)",
    "📈 MoM তুলনা ও AI নোট",
    "🏢 অঞ্চল ও ৬ শাখার সারসংক্ষেপ",
])

with tab1:
    st.caption("মোবাইল বা কম্পিউটার থেকে **Target** ও **Actual** কলাম এডিট করে নিচে Save চাপুন।")
    edited_df = st.data_editor(
        df_monthly[["Month", "Target", "Actual"]],
        use_container_width=True,
        hide_index=True,
        num_rows="fixed",
        key=f"editor_{selected_entity}_{row_key}",
    )
    if st.button("💾 এডিট করা ডাটা স্থায়ীভাবে সেভ করুন", type="primary"):
        edits.setdefault(selected_entity, {}).setdefault(row_key, {})
        for _, row in edited_df.iterrows():
            m = row["Month"]
            edits[selected_entity][row_key][m] = {
                "target": _to_float(row["Target"]),
                "actual": _to_float(row["Actual"]),
            }
        save_edits(edits)
        st.success("মাসিক টার্গেট ও অর্জন সংরক্ষিত হয়েছে!")
        st.rerun()

    # Recompute variance with current edits for display
    disp = edited_df.copy()
    disp["Target"] = disp["Target"].apply(_to_float)
    disp["Actual"] = disp["Actual"].apply(_to_float)
    disp["Variance"] = disp["Actual"] - disp["Target"]
    disp["Achievement %"] = np.where(disp["Target"] != 0, disp["Actual"] / disp["Target"] * 100.0, 0.0).round(2)
    st.dataframe(
        disp.style.applymap(style_variance, subset=["Variance"]).format({
            "Target": "{:,.0f}",
            "Actual": "{:,.0f}",
            "Variance": "{:+,.0f}",
            "Achievement %": "{:.2f}%",
        }),
        use_container_width=True,
        hide_index=True,
    )

with tab2:
    st.subheader(f"{selected_entity} — Month-over-Month তুলনা")
    st.dataframe(
        df_monthly.style.applymap(style_variance, subset=["Variance", "MoM Growth %"]).format({
            "Target": "{:,.0f}",
            "Actual": "{:,.0f}",
            "Variance": "{:+,.0f}",
            "Achievement %": "{:.2f}%",
            "MoM Growth %": "{:+.2f}%",
        }),
        use_container_width=True,
        hide_index=True,
    )
    st.line_chart(df_monthly.set_index("Month")[["Target", "Actual"]])

    st.markdown("### 🤖 AI বিশ্লেষণ সারসংক্ষেপ")
    for note in ai_insight_summary(df_monthly, selected_entity, STAGE_1_ROWS[metric_row_choice]):
        st.markdown(f"* {note}")

with tab3:
    st.subheader("খুলশী অঞ্চল ও ৬টি শাখার তুলনা")
    comp_rows = []
    for ent in available_entities:
        r_vals = state[ent].get(row_key, {}).get("values", {})
        e_ent = edits.get(ent, {}).get(row_key, {})
        tot_t = sum(_to_float(e_ent.get(m, {}).get("target", r_vals.get(m, 0.0))) for _, m in MONTH_COLS)
        tot_a = sum(_to_float(e_ent.get(m, {}).get("actual", r_vals.get(m, 0.0))) for _, m in MONTH_COLS)
        var = tot_a - tot_t
        ach = (tot_a / tot_t * 100.0) if tot_t else 0.0
        comp_rows.append({
            "Entity": ent,
            "Annual Target": tot_t,
            "Annual Actual": tot_a,
            "Variance": var,
            "Achievement %": round(ach, 2),
        })
    df_comp = pd.DataFrame(comp_rows)
    st.dataframe(
        df_comp.style.applymap(style_variance, subset=["Variance"]).format({
            "Annual Target": "{:,.0f}",
            "Annual Actual": "{:,.0f}",
            "Variance": "{:+,.0f}",
            "Achievement %": "{:.2f}%",
        }),
        use_container_width=True,
        hide_index=True,
    )
