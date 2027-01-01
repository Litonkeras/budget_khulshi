import hashlib
import json
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="খুলসি বাজেট ড্যাশবোর্ড (এডিটেবল)",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

STORAGE_DIR = Path("budget_store")
STORAGE_DIR.mkdir(parents=True, exist_ok=True)
STATE_FILE = STORAGE_DIR / "active_budget.json"
UPLOAD_BACKUP_FILE = STORAGE_DIR / "uploaded_source.xlsx"
DEFAULT_FILE = Path("Khulshi Budget Dashboard.xlsx")

MONTH_COLS_DEFAULT = [
    "জুলাই '২৫", "আগস্ট '২৫", "সেপ্টেম্বর '২৫", "অক্টোবর '২৫",
    "নভেম্বর '২৫", "ডিসেম্বর '২৫", "জানুয়ারি '২৬", "ফেব্রুয়ারি '২৬",
    "মার্চ '২৬", "এপ্রিল '২৬", "মে '২৬", "জুন '২৬ (বার্ষিক)"
]


def _file_sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def parse_dashboard_sheet(file_path: Path) -> Tuple[pd.DataFrame, Dict]:
    """
    Khulshi Budget Dashboard.xlsx-এর প্রথম শিট ('Dashboard') থেকে
    ৫১টি কম্পোনেন্ট, জুন '২৫ (প্রকৃত) এবং মাসিক বাজেট/টার্গেট বের করে।
    """
    wb = openpyxl.load_workbook(file_path, data_only=True)
    sheet_name = "Dashboard" if "Dashboard" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]

    title_org = ws.cell(1, 1).value or "সোসাইটি ফর ডেভেলপমেন্ট ইনিশিয়েটিভস (এসডিআই)"
    part_name = ws.cell(4, 3).value or "২. খুলসি অঞ্চল (সমন্বিত আয়-ব্যয়)"
    headers = [ws.cell(11, c).value for c in range(4, 16)]
    month_labels = [str(h).strip() if h else MONTH_COLS_DEFAULT[i] for i, h in enumerate(headers)]

    records: List[Dict] = []
    for r in range(12, 63):
        seq = ws.cell(r, 1).value
        name = ws.cell(r, 2).value
        if name is None and seq is None:
            continue
        june25 = float(ws.cell(r, 3).value or 0.0)
        vals = [float(ws.cell(r, c).value or 0.0) for c in range(4, 16)]
        annual_sheet = float(ws.cell(r, 16).value or sum(vals[:11]))

        row_dict: Dict = {
            "ক্রমিক": int(seq) if isinstance(seq, (int, float)) else r - 11,
            "কম্পোনেন্ট": str(name).strip(),
            "জুন '২৫ (প্রকৃত)": june25,
        }
        for i, m in enumerate(month_labels):
            row_dict[m] = vals[i]
        row_dict["বার্ষিক_মূল"] = annual_sheet
        records.append(row_dict)

    df = pd.DataFrame(records)
    meta = {
        "org": str(title_org),
        "part": str(part_name),
        "months": month_labels,
        "source_name": file_path.name,
    }
    return df, meta


def save_state(payload: Dict) -> None:
    tmp = STATE_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(STATE_FILE)


def load_state() -> Optional[Dict]:
    if not STATE_FILE.exists():
        return None
    try:
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    except Exception:
        return None


def build_initial_state(file_path: Path, file_hash: str) -> Dict:
    target_df, meta = parse_dashboard_sheet(file_path)
    actual_df = target_df.copy()
    # শুরুতে অর্জন (Actual) কলামগুলো টার্গেটের কপি হিসেবে রাখা হয় যাতে ব্যবহারকারী সহজে এডিট করতে পারেন
    return {
        "file_hash": file_hash,
        "meta": meta,
        "target_records": target_df.to_dict(orient="records"),
        "actual_records": actual_df.to_dict(orient="records"),
    }


def export_excel_bytes(meta: Dict, target_df: pd.DataFrame, actual_df: pd.DataFrame, var_df: pd.DataFrame) -> bytes:
    import io

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        meta_df = pd.DataFrame([{"সংস্থা": meta.get("org", ""), "পার্ট": meta.get("part", ""), "সোর্স": meta.get("source_name", "")}])
        meta_df.to_excel(writer, sheet_name="Meta", index=False)
        target_df.to_excel(writer, sheet_name="Budget_Target", index=False)
        actual_df.to_excel(writer, sheet_name="Actual_Achievement", index=False)
        var_df.to_excel(writer, sheet_name="Variance_Summary", index=False)
    return output.getvalue()


def style_variance_table(df: pd.DataFrame):
    var_cols = [c for c in df.columns if c.startswith("ভ্যারিয়েন্স (")]
    num_cols = [c for c in df.columns if c not in ("ক্রমিক", "কম্পোনেন্ট", "স্ট্যাটাস")]

    def _color_var(val):
        if not isinstance(val, (int, float, np.floating)):
            return ""
        if val > 0:
            return "background-color: #dcfce7; color: #166534; font-weight: 600;"
        if val < 0:
            return "background-color: #fee2e2; color: #991b1b; font-weight: 600;"
        return ""

    fmt = {c: "{:,.0f}" for c in num_cols}
    styler = df.style.format(fmt, na_rep="-")
    if var_cols:
        styler = styler.map(_color_var, subset=var_cols)
    return styler


# --- মোবাইল-বান্ধব CSS ---
st.markdown(
    """
    <style>
        .block-container { padding-top: 1.2rem; padding-bottom: 2rem; }
        div[data-testid="stMetric"] {
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 10px;
            padding: 10px 14px;
        }
        @media (max-width: 768px) {
            .stDataFrame { font-size: 12px; }
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# --- স্টেট ইনিশিয়ালাইজেশন (ফাইল আপলোড করলে ডিলিট হবে না) ---
state = load_state()

with st.expander("📁 ফাইল আপলোড ও পারসিস্টেন্ট ব্যাকআপ", expanded=(state is None)):
    uploaded = st.file_uploader(
        "নতুন Excel ফাইল আপলোড করুন (.xlsx) — সেভ হলে রিলোডেও থাকবে",
        type=["xlsx"],
        key="budget_uploader",
    )
    col_u1, col_u2, col_u3 = st.columns([1, 1, 2])
    with col_u1:
        reset_to_uploaded = st.button("🔄 মূল আপলোড/ফাইল থেকে রিসেট")
    with col_u2:
        clear_saved = st.button("🗑️ সেভড ডেটা মুছুন")

    if uploaded is not None:
        raw_bytes = uploaded.getvalue()
        up_hash = _file_sha256(raw_bytes)
        if state is None or state.get("file_hash") != up_hash:
            UPLOAD_BACKUP_FILE.write_bytes(raw_bytes)
            state = build_initial_state(UPLOAD_BACKUP_FILE, up_hash)
            state["meta"]["source_name"] = uploaded.name
            save_state(state)
            st.success(f"'{uploaded.name}' সফলভাবে সংরক্ষিত হয়েছে (ডিস্ক ব্যাকআপে সেভড)।")

    if clear_saved:
        if STATE_FILE.exists():
            STATE_FILE.unlink()
        if UPLOAD_BACKUP_FILE.exists():
            UPLOAD_BACKUP_FILE.unlink()
        st.session_state.clear()
        st.warning("সেভড ডেটা মুছে ফেলা হয়েছে। পৃষ্ঠা রিফ্রেশ করুন।")
        st.stop()

    if state is None:
        source_path = UPLOAD_BACKUP_FILE if UPLOAD_BACKUP_FILE.exists() else DEFAULT_FILE
        if source_path.exists():
            src_hash = _file_sha256(source_path.read_bytes())
            state = build_initial_state(source_path, src_hash)
            save_state(state)
        else:
            st.error("কোনো Excel ফাইল পাওয়া যায়নি। অনুগ্রহ করে `Khulshi Budget Dashboard.xlsx` আপলোড করুন।")
            st.stop()

    if reset_to_uploaded:
        source_path = UPLOAD_BACKUP_FILE if UPLOAD_BACKUP_FILE.exists() else DEFAULT_FILE
        if source_path.exists():
            src_hash = _file_sha256(source_path.read_bytes())
            state = build_initial_state(source_path, src_hash)
            save_state(state)
            st.rerun()

meta = state["meta"]
target_df = pd.DataFrame(state["target_records"])
actual_df = pd.DataFrame(state["actual_records"])
months: List[str] = meta.get("months", MONTH_COLS_DEFAULT)

# --- হেডার ---
st.title("📊 খুলসি বাজেট ড্যাশবোর্ড — ডায়নামিক এডিটর")
st.caption(f"{meta.get('org', '')} | {meta.get('part', '')} | সোর্স: `{meta.get('source_name', '')}`")

# --- ফিল্টার ও ভিউ কন্ট্রোল (মোবাইল ও ডেস্কটপ) ---
f1, f2, f3 = st.columns([2, 2, 1.5])
with f1:
    selected_months = st.multiselect(
        "মাস নির্বাচন করুন (তুলনা ও KPI-এর জন্য)",
        options=months,
        default=months[:11] if len(months) >= 11 else months,
    )
with f2:
    search_q = st.text_input("কম্পোনেন্ট খুঁজুন", placeholder="যেমন: বেতন, সার্ভিস চার্জ, সঞ্চয়...")
with f3:
    hide_zero = st.checkbox("শূন্য সারি লুকান", value=False)

if not selected_months:
    selected_months = months

# --- KPI হিসাব ---
def _sum_rows(df: pd.DataFrame, row_indices: List[int], cols: List[str]) -> float:
    sub = df[df["ক্রমিক"].isin(row_indices)]
    return float(sub[cols].sum().sum()) if not sub.empty else 0.0

income_ids = [1, 2, 3]
expense_ids = list(range(4, 47))

t_income = _sum_rows(target_df, income_ids, selected_months)
a_income = _sum_rows(actual_df, income_ids, selected_months)
t_expense = _sum_rows(target_df, expense_ids, selected_months)
a_expense = _sum_rows(actual_df, expense_ids, selected_months)

t_surplus = t_income - t_expense
a_surplus = a_income - a_expense
surplus_var = a_surplus - t_surplus

k1, k2, k3, k4 = st.columns(4)
k1.metric("টার্গেট আয়", f"৳{t_income/1e7:,.2f} Cr", f"অর্জন: ৳{a_income/1e7:,.2f} Cr")
k2.metric("টার্গেট ব্যয়", f"৳{t_expense/1e7:,.2f} Cr", f"অর্জন: ৳{a_expense/1e7:,.2f} Cr")
k3.metric("টার্গেট উদ্বৃত্ত", f"৳{t_surplus/1e7:,.2f} Cr", f"অর্জন: ৳{a_surplus/1e7:,.2f} Cr")
k4.metric("উদ্বৃত্ত ভ্যারিয়েন্স", f"৳{surplus_var/1e7:,.2f} Cr", f"{(surplus_var/abs(t_surplus)*100) if t_surplus else 0:+.1f}%")

# --- ট্যাবসমূহ ---
tab_edit_target, tab_edit_actual, tab_compare, tab_export = st.tabs([
    "✏️ বাজেট টার্গেট এডিট",
    "🎯 অর্জন (Actual) এডিট",
    "📋 তুলনা ও ভ্যারিয়েন্স",
    "💾 ডাউনলোড ও ব্যাকআপ",
])

editable_cols = ["ক্রমিক", "কম্পোনেন্ট", "জুন '২৫ (প্রকৃত)"] + months

def _filter_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if search_q.strip():
        out = out[out["কম্পোনেন্ট"].str.contains(search_q.strip(), case=False, na=False)]
    if hide_zero:
        num_cols = [c for c in months if c in out.columns]
        out = out[out[num_cols].abs().sum(axis=1) > 0]
    return out

with tab_edit_target:
    st.info("কম্পিউটার বা মোবাইলের যেকোনো সেলে টার্গেট বসিয়ে নিচের **'টার্গেট সেভ করুন'** বাটনে চাপ দিন।")
    view_t = _filter_df(target_df)[editable_cols]
    edited_t = st.data_editor(
        view_t,
        use_container_width=True,
        num_rows="fixed",
        disabled=["ক্রমিক", "কম্পোনেন্ট"],
        key="editor_target",
        height=520,
    )
    if st.button("💾 বাজেট টার্গেট সেভ করুন", type="primary"):
        merged_t = target_df.set_index("ক্রমিক")
        merged_t.update(edited_t.set_index("ক্রমিক"))
        target_df = merged_t.reset_index()
        state["target_records"] = target_df.to_dict(orient="records")
        save_state(state)
        st.success("বাজেট টার্গেট সংরক্ষিত হয়েছে!")
        st.rerun()

with tab_edit_actual:
    st.info("মাসিক প্রকৃত অর্জন (Actual) এডিট করুন। ফাইল আপলোড বা পেজ রিলোডের পরও এটি মুছে যাবে না।")
    view_a = _filter_df(actual_df)[editable_cols]
    edited_a = st.data_editor(
        view_a,
        use_container_width=True,
        num_rows="fixed",
        disabled=["ক্রমিক", "কম্পোনেন্ট"],
        key="editor_actual",
        height=520,
    )
    if st.button("💾 অর্জন (Actual) সেভ করুন", type="primary"):
        merged_a = actual_df.set_index("ক্রমিক")
        merged_a.update(edited_a.set_index("ক্রমিক"))
        actual_df = merged_a.reset_index()
        state["actual_records"] = actual_df.to_dict(orient="records")
        save_state(state)
        st.success("অর্জন (Actual) সংরক্ষিত হয়েছে!")
        st.rerun()

with tab_compare:
    base_comp = _filter_df(target_df)[["ক্রমিক", "কম্পোনেন্ট"]].copy()
    t_sub = target_df.set_index("ক্রমিক")[selected_months].sum(axis=1)
    a_sub = actual_df.set_index("ক্রমিক")[selected_months].sum(axis=1)

    comp_df = pd.DataFrame({
        "ক্রমিক": base_comp["ক্রমিক"],
        "কম্পোনেন্ট": base_comp["কম্পোনেন্ট"],
        "নির্বাচিত টার্গেট": base_comp["ক্রমিক"].map(t_sub).fillna(0.0),
        "নির্বাচিত অর্জন": base_comp["ক্রমিক"].map(a_sub).fillna(0.0),
    })
    comp_df["ভ্যারিয়েন্স (৳)"] = comp_df["নির্বাচিত অর্জন"] - comp_df["নির্বাচিত টার্গেট"]
    comp_df["অর্জন %"] = np.where(
        comp_df["নির্বাচিত টার্গেট"] != 0,
        (comp_df["নির্বাচিত অর্জন"] / comp_df["নির্বাচিত টার্গেট"]) * 100.0,
        0.0,
    )
    comp_df["স্ট্যাটাস"] = np.where(
        comp_df["ভ্যারিয়েন্স (৳)"] > 0, "🟢 পজিটিভ",
        np.where(comp_df["ভ্যারিয়েন্স (৳)"] < 0, "🔴 নেগেটিভ", "⚪ সমান")
    )

    st.dataframe(style_variance_table(comp_df), use_container_width=True, height=540)

with tab_export:
    st.write("এডিট করা টার্গেট, অর্জন ও ভ্যারিয়েন্স সারসংক্ষেপ একসাথে Excel ফাইলে নামিয়ে নিন।")
    base_exp = target_df[["ক্রমিক", "কম্পোনেন্ট"]].copy()
    t_all = target_df.set_index("ক্রমিক")[months].sum(axis=1)
    a_all = actual_df.set_index("ক্রমিক")[months].sum(axis=1)
    var_export = pd.DataFrame({
        "ক্রমিক": base_exp["ক্রমিক"],
        "কম্পোনেন্ট": base_exp["কম্পোনেন্ট"],
        "বার্ষিক_টার্গেট": base_exp["ক্রমিক"].map(t_all).fillna(0.0),
        "বার্ষিক_অর্জন": base_exp["ক্রমিক"].map(a_all).fillna(0.0),
    })
    var_export["ভ্যারিয়েন্স"] = var_export["বার্ষিক_অর্জন"] - var_export["বার্ষিক_টার্গেট"]

    xlsx_bytes = export_excel_bytes(meta, target_df, actual_df, var_export)
    st.download_button(
        label="⬇️ আপডেটেড Excel ডাউনলোড (.xlsx)",
        data=xlsx_bytes,
        file_name="Khulshi_Budget_Updated.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
