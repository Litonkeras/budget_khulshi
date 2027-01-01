import hashlib
import json
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="খুলসি বাজেট ড্যাশবোর্ড (৯ পার্ট ড্রপডাউন)",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

STORAGE_DIR = Path("budget_store")
STORAGE_DIR.mkdir(parents=True, exist_ok=True)
STATE_FILE = STORAGE_DIR / "multi_part_budget.json"
UPLOAD_BACKUP_FILE = STORAGE_DIR / "uploaded_source.xlsx"
DEFAULT_FILE = Path("Khulshi Budget Dashboard.xlsx")

MONTH_COLS_DEFAULT = [
    "জুলাই '২৫", "আগস্ট '২৫", "সেপ্টেম্বর '২৫", "অক্টোবর '২৫",
    "নভেম্বর '২৫", "ডিসেম্বর '২৫", "জানুয়ারি '২৬", "ফেব্রুয়ারি '২৬",
    "মার্চ '২৬", "এপ্রিল '২৬", "মে '২৬", "জুন '২৬ (বার্ষিক)"
]


def _file_sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def parse_all_parts(file_path: Path) -> Tuple[Dict[str, Dict], Dict]:
    """
    Lists ও Parts_Data শিট পড়ে ৯টি পার্টের আলাদা টেবিল তৈরি করে।
    """
    wb = openpyxl.load_workbook(file_path, data_only=True)

    org_title = "সোসাইটি ফর ডেভেলপমেন্ট ইনিশিয়েটিভস (এসডিআই)"
    if "Dashboard" in wb.sheetnames:
        ws_d = wb["Dashboard"]
        org_title = ws_d.cell(1, 1).value or org_title
        headers = [ws_d.cell(11, c).value for c in range(4, 16)]
        month_labels = [str(h).strip() if h else MONTH_COLS_DEFAULT[i] for i, h in enumerate(headers)]
    else:
        month_labels = MONTH_COLS_DEFAULT

    lists_df = pd.read_excel(file_path, sheet_name="Lists") if "Lists" in wb.sheetnames else pd.DataFrame()
    parts_df = pd.read_excel(file_path, sheet_name="Parts_Data") if "Parts_Data" in wb.sheetnames else pd.DataFrame()

    part_order: List[str] = []
    part_meta: Dict[str, Dict] = {}

    if not lists_df.empty and "পার্টের নাম" in lists_df.columns:
        for _, r in lists_df.iterrows():
            p_name = str(r["পার্টের নাম"]).strip()
            if p_name and p_name not in part_order:
                part_order.append(p_name)
                part_meta[p_name] = {
                    "title": str(r.get("পার্টের শিরোনাম", p_name)),
                    "topic": str(r.get("মূল বিষয়", "")),
                    "expected_rows": int(r.get("প্রয়োজনীয় রো সংখ্যা", 0) or 0),
                    "sheet_ref": str(r.get("শিট নাম", "")),
                }

    if not parts_df.empty and "Part_Name" in parts_df.columns:
        for p_name in parts_df["Part_Name"].dropna().astype(str).str.strip().unique():
            if p_name not in part_order:
                part_order.append(p_name)
                part_meta[p_name] = {"title": p_name, "topic": "", "expected_rows": 0, "sheet_ref": ""}

    parts_data: Dict[str, Dict] = {}
    col_map = [f"Col_{i}" for i in range(2, 18)]  # Col_2 = June '25, Col_3..Col_14 = Months, Col_15..Col_17 = Totals

    for p_name in part_order:
        sub = parts_df[parts_df["Part_Name"].astype(str).str.strip() == p_name] if not parts_df.empty else pd.DataFrame()
        records: List[Dict] = []

        if not sub.empty:
            for idx, (_, row) in enumerate(sub.iterrows(), start=1):
                seq_val = row.get("Part_Seq", idx)
                seq = int(seq_val) if pd.notna(seq_val) else idx
                comp_name = str(row.get("Component") or row.get("Raw_Label") or f"Row {idx}").strip()

                vals = [float(row.get(c, 0.0) or 0.0) if pd.notna(row.get(c, 0.0)) else 0.0 for c in col_map]
                june25 = vals[0]
                m_vals = vals[1:13]  # 12 columns matching Dashboard months

                rec = {
                    "ক্রমিক": seq,
                    "কম্পোনেন্ট": comp_name,
                    "জুন '২৫ (প্রকৃত)": june25,
                }
                for i, m_label in enumerate(month_labels):
                    rec[m_label] = m_vals[i] if i < len(m_vals) else 0.0
                records.append(rec)

        df = pd.DataFrame(records) if records else pd.DataFrame(
            columns=["ক্রমিক", "কম্পোনেন্ট", "জুন '২৫ (প্রকৃত)"] + month_labels
        )
        parts_data[p_name] = {
            "meta": part_meta.get(p_name, {"title": p_name, "topic": "", "expected_rows": 0, "sheet_ref": ""}),
            "target": df.to_dict(orient="records"),
            "actual": df.to_dict(orient="records"),
        }

    global_meta = {
        "org": str(org_title),
        "months": month_labels,
        "part_order": part_order,
        "source_name": file_path.name,
    }
    return parts_data, global_meta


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


def build_state_from_file(file_path: Path, file_hash: str, source_name: Optional[str] = None) -> Dict:
    parts_data, global_meta = parse_all_parts(file_path)
    if source_name:
        global_meta["source_name"] = source_name
    return {
        "file_hash": file_hash,
        "meta": global_meta,
        "parts": parts_data,
    }


def export_all_parts_excel(state: Dict) -> bytes:
    import io

    out = io.BytesIO()
    months = state["meta"]["months"]
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        summary_rows = []
        for p_name in state["meta"]["part_order"]:
            p_obj = state["parts"][p_name]
            t_df = pd.DataFrame(p_obj["target"])
            a_df = pd.DataFrame(p_obj["actual"])
            t_sum = float(t_df[months].sum().sum()) if not t_df.empty else 0.0
            a_sum = float(a_df[months].sum().sum()) if not a_df.empty else 0.0
            summary_rows.append({
                "পার্ট": p_name,
                "রো সংখ্যা": len(t_df),
                "মোট টার্গেট": t_sum,
                "মোট অর্জন": a_sum,
                "ভ্যারিয়েন্স": a_sum - t_sum,
            })
            sheet_safe = p_name[:31].replace(":", "").replace("/", "-")
            if not t_df.empty:
                comp_sheet = t_df[["ক্রমিক", "কম্পোনেন্ট"]].copy()
                comp_sheet["টার্গেট_মোট"] = t_df[months].sum(axis=1)
                comp_sheet["অর্জন_মোট"] = a_df[months].sum(axis=1)
                comp_sheet["ভ্যারিয়েন্স"] = comp_sheet["অর্জন_মোট"] - comp_sheet["টার্গেট_মোট"]
                comp_sheet.to_excel(writer, sheet_name=sheet_safe, index=False)
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="All_Parts_Summary", index=False)
    return out.getvalue()


def style_variance(df: pd.DataFrame):
    num_cols = [c for c in df.columns if c not in ("ক্রমিক", "কম্পোনেন্ট", "স্ট্যাটাস")]

    def _color(val):
        if not isinstance(val, (int, float, np.floating)):
            return ""
        if val > 0:
            return "background-color: #dcfce7; color: #166534; font-weight: 600;"
        if val < 0:
            return "background-color: #fee2e2; color: #991b1b; font-weight: 600;"
        return ""

    styler = df.style.format({c: "{:,.0f}" for c in num_cols}, na_rep="-")
    if "ভ্যারিয়েন্স (৳)" in df.columns:
        styler = styler.map(_color, subset=["ভ্যারিয়েন্স (৳)"])
    return styler


# --- স্টেট লোড ও আপলোড ব্যাকআপ ---
state = load_state()

with st.expander("📁 ফাইল আপলোড ও পারসিস্টেন্ট ব্যাকআপ", expanded=(state is None)):
    uploaded = st.file_uploader("Excel ফাইল আপলোড করুন (.xlsx)", type=["xlsx"], key="multi_uploader")
    c1, c2 = st.columns(2)
    with c1:
        if st.button("🔄 মূল ফাইল থেকে সব পার্ট রিসেট"):
            src = UPLOAD_BACKUP_FILE if UPLOAD_BACKUP_FILE.exists() else DEFAULT_FILE
            if src.exists():
                state = build_state_from_file(src, _file_sha256(src.read_bytes()), src.name)
                save_state(state)
                st.rerun()
    with c2:
        if st.button("🗑️ সেভড ডেটা মুছুন"):
            for f in (STATE_FILE, UPLOAD_BACKUP_FILE):
                if f.exists():
                    f.unlink()
            st.session_state.clear()
            st.warning("সেভড ডেটা মুছে গেছে। রিফ্রেশ করুন।")
            st.stop()

    if uploaded is not None:
        raw = uploaded.getvalue()
        h = _file_sha256(raw)
        if state is None or state.get("file_hash") != h:
            UPLOAD_BACKUP_FILE.write_bytes(raw)
            state = build_state_from_file(UPLOAD_BACKUP_FILE, h, uploaded.name)
            save_state(state)
            st.success(f"'{uploaded.name}'-এর সব পার্ট সংরক্ষিত হয়েছে!")

    if state is None:
        src = UPLOAD_BACKUP_FILE if UPLOAD_BACKUP_FILE.exists() else DEFAULT_FILE
        if src.exists():
            state = build_state_from_file(src, _file_sha256(src.read_bytes()), src.name)
            save_state(state)
        else:
            st.error("ফাইল পাওয়া যায়নি। `Khulshi Budget Dashboard.xlsx` আপলোড করুন।")
            st.stop()

meta = state["meta"]
months: List[str] = meta["months"]
part_order: List[str] = meta["part_order"]

st.title("📊 খুলসি বাজেট ড্যাশবোর্ড — ৯ পার্ট ড্রপডাউন")
st.caption(f"{meta['org']} | সোর্স: `{meta['source_name']}`")

# --- মূল পার্ট ড্রপডাউন ---
selected_part = st.selectbox(
    "পার্ট নির্বাচন করুন (Dropdown):",
    options=part_order,
    index=part_order.index("২. খুলসি অঞ্চল (সমন্বিত আয়-ব্যয়)") if "২. খুলসি অঞ্চল (সমন্বিত আয়-ব্যয়)" in part_order else 0,
)

p_obj = state["parts"][selected_part]
p_meta = p_obj["meta"]
target_df = pd.DataFrame(p_obj["target"])
actual_df = pd.DataFrame(p_obj["actual"])

st.info(f"**{p_meta.get('title', selected_part)}** — বিষয়: *{p_meta.get('topic', '-')}* | রো সংখ্যা: **{len(target_df)}**")

if target_df.empty:
    st.warning("এই পার্টে (`৯. STD সঞ্চয় আমানত`) মূল ফাইলে কোনো ডেটা নেই। নিচে চাইলে নতুন সারি যোগ করে শুরু করতে পারেন।")
    if st.button("➕ ১টি খালি সারি যোগ করুন"):
        new_row = {"ক্রমিক": 1, "কম্পোনেন্ট": "STD সঞ্চয় আমানত", "জুন '২৫ (প্রকৃত)": 0.0, **{m: 0.0 for m in months}}
        p_obj["target"] = [new_row]
        p_obj["actual"] = [new_row]
        save_state(state)
        st.rerun()
    st.stop()

# --- ফিল্টার ---
f1, f2, f3 = st.columns([2.5, 2, 1.5])
with f1:
    sel_months = st.multiselect("মাস নির্বাচন করুন", options=months, default=months[:11] if len(months) >= 11 else months)
with f2:
    q = st.text_input("কম্পোনেন্ট খুঁজুন", placeholder="নাম লিখে খুঁজুন...")
with f3:
    hide_zero = st.checkbox("শূন্য সারি লুকান", value=False)

if not sel_months:
    sel_months = months

def _filter(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if q.strip():
        out = out[out["কম্পোনেন্ট"].str.contains(q.strip(), case=False, na=False)]
    if hide_zero:
        out = out[out[months].abs().sum(axis=1) > 0]
    return out

t_total = float(target_df[sel_months].sum().sum())
a_total = float(actual_df[sel_months].sum().sum())
var_total = a_total - t_total

k1, k2, k3 = st.columns(3)
k1.metric("নির্বাচিত মোট টার্গেট", f"৳{t_total/1e7:,.2f} Cr")
k2.metric("নির্বাচিত মোট অর্জন", f"৳{a_total/1e7:,.2f} Cr")
k3.metric("ভ্যারিয়েন্স (অর্জন - টার্গেট)", f"৳{var_total/1e7:,.2f} Cr", f"{(var_total/abs(t_total)*100) if t_total else 0:+.1f}%")

tab1, tab2, tab3, tab4 = st.tabs(["✏️ টার্গেট এডিট", "🎯 অর্জন এডিট", "📋 তুলনা ও ভ্যারিয়েন্স", "💾 সব পার্ট এক্সপোর্ট"])
cols = ["ক্রমিক", "কম্পোনেন্ট", "জুন '২৫ (প্রকৃত)"] + months

with tab1:
    ed_t = st.data_editor(
        _filter(target_df)[cols],
        use_container_width=True,
        disabled=["ক্রমিক", "কম্পোনেন্ট"],
        key=f"ed_t_{selected_part}",
        height=500,
    )
    if st.button("💾 এই পার্টের টার্গেট সেভ করুন", type="primary"):
        m = target_df.set_index("ক্রমিক")
        m.update(ed_t.set_index("ক্রমিক"))
        p_obj["target"] = m.reset_index().to_dict(orient="records")
        save_state(state)
        st.success(f"'{selected_part}'-এর টার্গেট সেভ হয়েছে!")
        st.rerun()

with tab2:
    ed_a = st.data_editor(
        _filter(actual_df)[cols],
        use_container_width=True,
        disabled=["ক্রমিক", "কম্পোনেন্ট"],
        key=f"ed_a_{selected_part}",
        height=500,
    )
    if st.button("💾 এই পার্টের অর্জন সেভ করুন", type="primary"):
        m = actual_df.set_index("ক্রমিক")
        m.update(ed_a.set_index("ক্রমিক"))
        p_obj["actual"] = m.reset_index().to_dict(orient="records")
        save_state(state)
        st.success(f"'{selected_part}'-এর অর্জন সেভ হয়েছে!")
        st.rerun()

with tab3:
    base = _filter(target_df)[["ক্রমিক", "কম্পোনেন্ট"]].copy()
    t_map = target_df.set_index("ক্রমিক")[sel_months].sum(axis=1)
    a_map = actual_df.set_index("ক্রমিক")[sel_months].sum(axis=1)
    comp = pd.DataFrame({
        "ক্রমিক": base["ক্রমিক"],
        "কম্পোনেন্ট": base["কম্পোনেন্ট"],
        "টার্গেট": base["ক্রমিক"].map(t_map).fillna(0.0),
        "অর্জন": base["ক্রমিক"].map(a_map).fillna(0.0),
    })
    comp["ভ্যারিয়েন্স (৳)"] = comp["অর্জন"] - comp["টার্গেট"]
    comp["অর্জন %"] = np.where(comp["টার্গেট"] != 0, comp["অর্জন"] / comp["টার্গেট"] * 100.0, 0.0)
    comp["স্ট্যাটাস"] = np.where(comp["ভ্যারিয়েন্স (৳)"] > 0, "🟢 পজিটিভ", np.where(comp["ভ্যারিয়েন্স (৳)"] < 0, "🔴 নেগেটিভ", "⚪ সমান"))
    st.dataframe(style_variance(comp), use_container_width=True, height=520)

with tab4:
    st.write("সব পার্টের সামারি ও আপডেটেড টার্গেট/অর্জন একসাথে Excel-এ নামান।")
    st.download_button(
        "⬇️ সব পার্টের আপডেটেড Excel (.xlsx)",
        data=export_all_parts_excel(state),
        file_name="Khulshi_All_Parts_Updated.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
