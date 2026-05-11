import streamlit as st
import pandas as pd
import numpy as np
import io
import json
import zipfile
import os
import base64
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference

st.set_page_config(page_title="Trade & Pricing Dashboard", layout="wide", page_icon="📦")

# ── Global CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .main-header {
        font-size: 2rem; font-weight: 700; color: #0f2744;
        border-bottom: 3px solid #1d6fa4; padding-bottom: 0.4rem; margin-bottom: 1.2rem;
    }
    .section-header {
        font-size: 1.05rem; font-weight: 600; color: #1d6fa4;
        background: #f0f6ff; padding: 0.4rem 0.9rem;
        border-left: 4px solid #1d6fa4; border-radius: 4px; margin: 0.9rem 0 0.4rem 0;
    }
    .info-box {
        background: #e8f4f8; border: 1px solid #b3d9ee;
        padding: 0.6rem 1rem; border-radius: 6px; margin: 0.5rem 0; font-size: 0.88rem; color: #0f2744;
    }
    .warn-box {
        background: #fff8e1; border: 1px solid #ffe082;
        padding: 0.6rem 1rem; border-radius: 6px; margin: 0.5rem 0; font-size: 0.88rem; color: #5d4037;
    }
    .kpi-card {
        background: linear-gradient(135deg, #0f2744 0%, #1d6fa4 100%);
        border-radius: 10px; padding: 1rem 1.2rem; color: white; text-align: center;
    }
    .kpi-val { font-size: 1.6rem; font-weight: 700; font-family: monospace; }
    .kpi-lbl { font-size: 0.76rem; opacity: 0.82; margin-top: 0.2rem; }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-header">📦 Trade Data & Market Price Monitor</div>', unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# SECTION 0 — FILE UPLOAD (ZIP or individual)
# ══════════════════════════════════════════════════════════════════════════════
st.markdown('<div class="section-header">📦 Upload Files — ZIP or Individual</div>', unsafe_allow_html=True)

upload_mode = st.radio("Upload mode", ["🗂️ ZIP file (all files at once)", "📄 Individual files"], horizontal=True)

_raw = {}

KNOWN_PATTERNS = {
    "mat_exp": ["materials_export", "material_export", "mat_exp", "materials export"],
    "mat_imp": ["materials_import", "material_import", "mat_imp", "materials import"],
    "exp":     ["exports", "export"],
    "imp":     ["imports", "import"],
    "pricing": ["pricing", "price", "hs_assigned", "final_pricing"],
}

def guess_file_type(filename):
    fn = filename.lower().replace(" ", "_")
    for key, patterns in KNOWN_PATTERNS.items():
        for p in patterns:
            if p.lower().replace(" ", "_") in fn:
                return key
    return "skip"

@st.cache_data(show_spinner=False)
def read_xlsx_bytes(b, name):
    xl = pd.ExcelFile(io.BytesIO(b))
    sheet = next(
        (s for s in xl.sheet_names if any(k in s.lower() for k in ["import", "export", "sheet"])),
        xl.sheet_names[0]
    )
    return pd.read_excel(io.BytesIO(b), sheet_name=sheet)

if upload_mode == "🗂️ ZIP file (all files at once)":
    zip_file = st.file_uploader("Upload ZIP containing all trade + pricing files", type=["zip"])
    if zip_file:
        with zipfile.ZipFile(io.BytesIO(zip_file.read())) as zf:
            xlsx_files = [n for n in zf.namelist() if n.endswith(".xlsx") and not n.startswith("__")]
            assigned = {}
            for fname in xlsx_files:
                base = os.path.basename(fname)
                assigned[base] = (guess_file_type(base), zf.read(fname))

            st.markdown("**Review file assignments — correct if needed:**")
            type_opts = ["mat_exp", "mat_imp", "exp", "imp", "pricing", "skip"]
            final_assign = {}
            cols = st.columns(min(len(assigned), 3))
            for i, (fname, (gtype, data)) in enumerate(assigned.items()):
                with cols[i % len(cols)]:
                    idx = type_opts.index(gtype) if gtype in type_opts else 5
                    chosen = st.selectbox(f"`{fname}`", type_opts, index=idx, key=f"assign_{i}")
                    final_assign[fname] = (chosen, data)

            for fname, (ftype, data) in final_assign.items():
                if ftype != "skip":
                    try:
                        _raw[ftype] = read_xlsx_bytes(data, fname)
                    except Exception as e:
                        st.warning(f"Could not read {fname}: {e}")
        if _raw:
            st.success(f"✅ Loaded: {', '.join(_raw.keys())}")
else:
    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown("**HS6 Materials**")
        f1 = st.file_uploader("Materials Exports (HS6)", type=["xlsx"], key="uf_mat_exp")
        f2 = st.file_uploader("Materials Imports (HS6)", type=["xlsx"], key="uf_mat_imp")
    with c2:
        st.markdown("**HS8 Trade**")
        f3 = st.file_uploader("Exports (HS8)", type=["xlsx"], key="uf_exp")
        f4 = st.file_uploader("Imports (HS8)", type=["xlsx"], key="uf_imp")
    with c3:
        st.markdown("**Pricing Data**")
        f5 = st.file_uploader("Pricing Data (HS Assigned)", type=["xlsx"], key="uf_pricing")
    if f1: _raw["mat_exp"] = read_xlsx_bytes(f1.read(), f1.name)
    if f2: _raw["mat_imp"] = read_xlsx_bytes(f2.read(), f2.name)
    if f3: _raw["exp"]     = read_xlsx_bytes(f3.read(), f3.name)
    if f4: _raw["imp"]     = read_xlsx_bytes(f4.read(), f4.name)
    if f5: _raw["pricing"] = read_xlsx_bytes(f5.read(), f5.name)

if not _raw:
    st.markdown('<div class="info-box">⬆️ Upload files above to begin.</div>', unsafe_allow_html=True)
    st.stop()

dfs = _raw.copy()

has_hs6_exp = "mat_exp" in dfs
has_hs6_imp = "mat_imp" in dfs
has_hs8_exp = "exp" in dfs
has_hs8_imp = "imp" in dfs
has_pricing = "pricing" in dfs

# ── HS8 column rename ─────────────────────────────────────────────────────────
HS8_COL_MAP = {
    "الشهر": "Month", "رمز النظام المنسق": "HS_Code",
    "الوصف الإحصائي لرمز النظام المنسق باللغة العربية": "Description_AR",
    "القيمة (ر.ع)": "Value_OMR", "الوزن (ك.ج)": "Weight_KG",
}
if has_hs8_exp:
    dfs["exp"] = dfs["exp"].rename(columns=HS8_COL_MAP)
    dfs["exp"]["Year"] = pd.to_datetime(dfs["exp"]["Month"], errors="coerce").dt.year
    dfs["exp"]["HS6"]  = dfs["exp"]["HS_Code"].astype(str).str[:6]
if has_hs8_imp:
    dfs["imp"] = dfs["imp"].rename(columns=HS8_COL_MAP)
    dfs["imp"]["Year"] = pd.to_datetime(dfs["imp"]["Month"], errors="coerce").dt.year
    dfs["imp"]["HS6"]  = dfs["imp"]["HS_Code"].astype(str).str[:6]

# ── Pricing data prep ─────────────────────────────────────────────────────────
if has_pricing:
    pr = dfs["pricing"].copy()
    pr.columns = pr.columns.str.strip()
    PCOL = {
        "إسم الشركة": "Company", "المحافظة": "Governorate",
        "السنة": "Year", "سعر المبيع": "Price",
        "الوصف": "Description", "HS Code": "HS_Code_Assign",
        "Match Confidence": "Confidence", "تاريخ التسعير": "Period",
        "المنتج": "Product", "الوحدة": "Unit",
    }
    for ar, en in PCOL.items():
        matches = [c for c in pr.columns if c.strip() == ar]
        if matches:
            pr = pr.rename(columns={matches[0]: en})
    pr["Price"]          = pd.to_numeric(pr.get("Price", pd.Series(dtype=float)), errors="coerce")
    pr["Year"]           = pd.to_numeric(pr.get("Year",  pd.Series(dtype=float)), errors="coerce").astype("Int64")
    pr["Governorate"]    = pr["Governorate"].astype(str).str.strip() if "Governorate" in pr.columns else "Unknown"
    pr["Company"]        = pr["Company"].astype(str).str.strip()     if "Company"     in pr.columns else "Unknown"
    pr["HS_Code_Assign"] = pr["HS_Code_Assign"].astype(str).str.strip() if "HS_Code_Assign" in pr.columns else ""
    dfs["pricing"]       = pr


# ══════════════════════════════════════════════════════════════════════════════
# SECTION A — TRADE FILTER (HS6 / HS8)
# ══════════════════════════════════════════════════════════════════════════════
st.markdown("---")
st.markdown('<div class="main-header" style="font-size:1.6rem;">🔎 Section A — Trade Data Filter (HS6 / HS8)</div>', unsafe_allow_html=True)

direction_options = []
if has_hs6_exp or has_hs8_exp: direction_options.append("Exports")
if has_hs6_imp or has_hs8_imp: direction_options.append("Imports")
if len(direction_options) == 2: direction_options.append("Both")

if not direction_options:
    st.info("Upload Exports or Imports files to use this section.")
else:
    st.markdown('<div class="section-header">🔄 Trade Direction</div>', unsafe_allow_html=True)
    direction   = st.radio("Select Trade Direction", direction_options, horizontal=True)
    include_exp = direction in ("Exports", "Both")
    include_imp = direction in ("Imports", "Both")

    def get_hs6_lookup():
        frames = []
        if include_exp and has_hs6_exp: frames.append(dfs["mat_exp"][["HS_6DG","ENG_DESC"]].drop_duplicates())
        if include_imp and has_hs6_imp: frames.append(dfs["mat_imp"][["HS_6DG","ENG_DESC"]].drop_duplicates())
        if not frames: return {}
        combined = pd.concat(frames).drop_duplicates(subset=["HS_6DG"])
        combined["HS_6DG"] = combined["HS_6DG"].astype(int)
        return {row["HS_6DG"]: f"{row['HS_6DG']} — {str(row['ENG_DESC']).strip()[:80]}" for _, row in combined.iterrows()}

    hs6_labels = get_hs6_lookup()

    st.markdown('<div class="section-header">🔹 Step 1 — Select HS6 Codes</div>', unsafe_allow_html=True)
    if not hs6_labels:
        st.warning("No HS6 Materials file uploaded for this direction.")
        selected_hs6_codes = []
    else:
        sorted_codes   = sorted(hs6_labels.keys())
        sel_hs6_lbls   = st.multiselect("Select HS6 Code(s)", options=[hs6_labels[c] for c in sorted_codes])
        selected_hs6_codes = [c for c in sorted_codes if hs6_labels[c] in sel_hs6_lbls]

    def hs6_avail_years(df):
        return sorted(set(int(c.split(" ")[0]) for c in df.columns if str(c).startswith("20") and "(" in c))

    def filter_hs6(df, codes, years, metric):
        out = df[df["HS_6DG"].astype(int).isin(codes)].copy()
        base = ["HS_6DG","ENG_DESC","COUNTRY"]
        mc = []
        for y in sorted(years):
            if metric in ["Value in OMR","Both"]:
                col = f"{y} (Value in OMR)"
                if col in df.columns: mc.append(col)
            if metric in ["Weight in KG","Both"]:
                col = f"{y} (Weight in KG)"
                if col in df.columns: mc.append(col)
        return out[[c for c in base + mc if c in out.columns]]

    def filter_hs8(df, hs6c, hs8c, years, metric):
        out = df[df["HS6"].isin([str(c)[:6] for c in hs6c])].copy()
        if hs8c: out = out[out["HS_Code"].isin(hs8c)]
        if years: out = out[out["Year"].isin(years)]
        base = ["Month","Year","HS_Code","Description_AR","HS6"]
        mc = []
        if metric in ["Value (OMR)","Both"]: mc.append("Value_OMR")
        if metric in ["Weight (KG)","Both"]: mc.append("Weight_KG")
        return out[[c for c in base + mc if c in out.columns]]

    def hs8_selector(df, lbl, key):
        sub = df[df["HS6"].isin([str(c)[:6] for c in selected_hs6_codes])]
        if sub.empty: st.info(f"No HS8 codes match ({lbl})."); return [], sub
        unique = sub[["HS_Code","Description_AR"]].drop_duplicates().sort_values("HS_Code")
        lmap = {r["HS_Code"]: f"{r['HS_Code']} — {str(r['Description_AR']).strip()[:80]}" for _, r in unique.iterrows()}
        sel  = st.multiselect(f"HS8 — {lbl} (empty = ALL)", list(lmap.values()), key=key)
        codes = [c for c, v in lmap.items() if v in sel]
        if not codes:
            codes = list(lmap.keys())
            st.caption(f"ℹ️ All HS8 codes included for {lbl}.")
        return codes, sub

    hs6_exp_f = hs6_imp_f = hs8_exp_f = hs8_imp_f = None
    sel_hs8_exp = sel_hs8_imp = []

    if selected_hs6_codes:
        st.markdown('<div class="section-header">📊 Step 2 — HS6 Metrics & Years</div>', unsafe_allow_html=True)
        ca, cb = st.columns(2)
        with ca: hs6_metric = st.radio("HS6 Values", ["Value in OMR","Weight in KG","Both"], horizontal=True)
        with cb:
            all_y6 = set()
            if include_exp and has_hs6_exp: all_y6.update(hs6_avail_years(dfs["mat_exp"]))
            if include_imp and has_hs6_imp: all_y6.update(hs6_avail_years(dfs["mat_imp"]))
            avail_y6 = sorted(all_y6)
            sel_y6 = st.multiselect("Year(s) for HS6", avail_y6, default=avail_y6[-3:] if len(avail_y6) >= 3 else avail_y6)

        if include_exp and has_hs6_exp: hs6_exp_f = filter_hs6(dfs["mat_exp"], selected_hs6_codes, sel_y6, hs6_metric)
        if include_imp and has_hs6_imp: hs6_imp_f = filter_hs6(dfs["mat_imp"], selected_hs6_codes, sel_y6, hs6_metric)

        if direction == "Both":
            t1, t2 = st.tabs(["📤 HS6 Exports", "📥 HS6 Imports"])
            with t1:
                if hs6_exp_f is not None: st.markdown(f"**{len(hs6_exp_f):,} rows**"); st.dataframe(hs6_exp_f.head(50), use_container_width=True)
            with t2:
                if hs6_imp_f is not None: st.markdown(f"**{len(hs6_imp_f):,} rows**"); st.dataframe(hs6_imp_f.head(50), use_container_width=True)
        elif direction == "Exports" and hs6_exp_f is not None:
            st.markdown(f"**{len(hs6_exp_f):,} rows**"); st.dataframe(hs6_exp_f.head(50), use_container_width=True)
        elif direction == "Imports" and hs6_imp_f is not None:
            st.markdown(f"**{len(hs6_imp_f):,} rows**"); st.dataframe(hs6_imp_f.head(50), use_container_width=True)

        if has_hs8_exp or has_hs8_imp:
            st.markdown('<div class="section-header">🔸 Step 3 — Select HS8 Codes</div>', unsafe_allow_html=True)
            if direction == "Both":
                ce, ci = st.columns(2)
                with ce:
                    st.markdown("**📤 Exports**")
                    if has_hs8_exp: sel_hs8_exp, _ = hs8_selector(dfs["exp"], "Exports", "hs8e")
                with ci:
                    st.markdown("**📥 Imports**")
                    if has_hs8_imp: sel_hs8_imp, _ = hs8_selector(dfs["imp"], "Imports", "hs8i")
            elif direction == "Exports" and has_hs8_exp:
                sel_hs8_exp, _ = hs8_selector(dfs["exp"], "Exports", "hs8e")
            elif direction == "Imports" and has_hs8_imp:
                sel_hs8_imp, _ = hs8_selector(dfs["imp"], "Imports", "hs8i")

            st.markdown('<div class="section-header">📊 Step 4 — HS8 Metrics & Years</div>', unsafe_allow_html=True)
            cc, cd = st.columns(2)
            with cc: hs8_metric = st.radio("HS8 Values", ["Value (OMR)","Weight (KG)","Both"], horizontal=True)
            with cd:
                all_y8 = set()
                if include_exp and has_hs8_exp: all_y8.update(dfs["exp"]["Year"].dropna().astype(int).tolist())
                if include_imp and has_hs8_imp: all_y8.update(dfs["imp"]["Year"].dropna().astype(int).tolist())
                avail_y8 = sorted(all_y8)
                sel_y8 = st.multiselect("Year(s) for HS8", avail_y8, default=avail_y8[-3:] if len(avail_y8) >= 3 else avail_y8)

            if include_exp and has_hs8_exp: hs8_exp_f = filter_hs8(dfs["exp"], selected_hs6_codes, sel_hs8_exp, sel_y8, hs8_metric)
            if include_imp and has_hs8_imp: hs8_imp_f = filter_hs8(dfs["imp"], selected_hs6_codes, sel_hs8_imp, sel_y8, hs8_metric)

            if direction == "Both":
                t3, t4 = st.tabs(["📤 HS8 Exports", "📥 HS8 Imports"])
                with t3:
                    if hs8_exp_f is not None: st.markdown(f"**{len(hs8_exp_f):,} rows**"); st.dataframe(hs8_exp_f.head(50), use_container_width=True)
                with t4:
                    if hs8_imp_f is not None: st.markdown(f"**{len(hs8_imp_f):,} rows**"); st.dataframe(hs8_imp_f.head(50), use_container_width=True)
            elif direction == "Exports" and hs8_exp_f is not None:
                st.markdown(f"**{len(hs8_exp_f):,} rows**"); st.dataframe(hs8_exp_f.head(50), use_container_width=True)
            elif direction == "Imports" and hs8_imp_f is not None:
                st.markdown(f"**{len(hs8_imp_f):,} rows**"); st.dataframe(hs8_imp_f.head(50), use_container_width=True)

    # ── Section A Download ────────────────────────────────────────────────────
    any_trade = any(df is not None and not df.empty for df in [hs6_exp_f, hs6_imp_f, hs8_exp_f, hs8_imp_f])
    if selected_hs6_codes and any_trade:
        st.markdown('<div class="section-header">⬇️ Download Trade Filtered Data</div>', unsafe_allow_html=True)
        FILLS = {"HS6 Exports":"1a3c5e","HS8 Exports":"0d4f3c","HS6 Imports":"5e1a1a","HS8 Imports":"4f2d0d"}

        def _write_sheet(wb, name, df):
            ws = wb.create_sheet(name)
            if df is None or df.empty: ws["A1"] = f"No data for {name}."; return
            ws.append(list(df.columns))
            for row in df.itertuples(index=False): ws.append(list(row))
            for cell in ws[1]:
                cell.fill = PatternFill("solid", fgColor=FILLS.get(name,"1a3c5e"))
                cell.font = Font(bold=True, color="FFFFFF", size=10)
                cell.alignment = Alignment(horizontal="center", wrap_text=True)
            ws.row_dimensions[1].height = 28
            for col in ws.columns:
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(
                    max(len(str(c.value) if c.value else "") + 3 for c in col), 40)
            ws.freeze_panes = "A2"

        def build_trade_excel():
            wb = Workbook(); wb.remove(wb.active)
            if include_exp: _write_sheet(wb, "HS6 Exports", hs6_exp_f); _write_sheet(wb, "HS8 Exports", hs8_exp_f)
            if include_imp: _write_sheet(wb, "HS6 Imports", hs6_imp_f); _write_sheet(wb, "HS8 Imports", hs8_imp_f)
            buf = io.BytesIO(); wb.save(buf); buf.seek(0); return buf

        dl1, dl2 = st.columns([2, 1])
        with dl1: fn = st.text_input("File name", value=f"Trade_{direction.replace(' ','_')}.xlsx")
        with dl2:
            st.markdown("<br>", unsafe_allow_html=True)
            st.download_button("⬇️ Download Excel", build_trade_excel(), fn,
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION B — TRADE BALANCE
# ══════════════════════════════════════════════════════════════════════════════
st.markdown("---")
st.markdown('<div class="main-header" style="font-size:1.5rem;">📊 Section B — Trade Balance Analysis</div>', unsafe_allow_html=True)

if not (has_hs6_exp or has_hs6_imp):
    st.info("Upload Materials (HS6) files to use this section.")
else:
    hs6_all  = set()
    hs6_desc = {}
    if has_hs6_exp:
        hs6_all.update(dfs["mat_exp"]["HS_6DG"].astype(int).unique())
        hs6_desc.update(dict(zip(dfs["mat_exp"]["HS_6DG"].astype(int), dfs["mat_exp"]["ENG_DESC"])))
    if has_hs6_imp:
        hs6_all.update(dfs["mat_imp"]["HS_6DG"].astype(int).unique())
        hs6_desc.update(dict(zip(dfs["mat_imp"]["HS_6DG"].astype(int), dfs["mat_imp"]["ENG_DESC"])))

    hs8_present = set()
    if has_hs8_exp: hs8_present.update(dfs["exp"]["HS6"].unique())
    if has_hs8_imp: hs8_present.update(dfs["imp"]["HS6"].unique())

    no_hs8  = sorted(hs6_all - hs8_present)
    has_hs8_set = sorted(hs6_all & hs8_present)

    st.markdown('<div class="section-header">🔍 Step A — Select HS6 Codes for Trade Balance</div>', unsafe_allow_html=True)
    sc1, sc2 = st.columns(2)
    with sc1:
        st.markdown(f"**🔴 Without HS8 data** `{len(no_hs8)} codes`")
        no_lbl  = {c: f"{c} — {str(hs6_desc.get(c,'')).strip()[:75]}" for c in no_hs8}
        sel_no  = st.multiselect("No HS8 breakdown", list(no_lbl.values()), key="tb_no")
        tb_no_codes = [c for c, v in no_lbl.items() if v in sel_no]
    with sc2:
        st.markdown(f"**🟢 With HS8 data** `{len(has_hs8_set)} codes`")
        has_lbl  = {c: f"{c} — {str(hs6_desc.get(c,'')).strip()[:75]}" for c in has_hs8_set}
        sel_has  = st.multiselect("HS8 detail available", list(has_lbl.values()), key="tb_has")
        tb_has_codes = [c for c, v in has_lbl.items() if v in sel_has]

    tb_codes = tb_no_codes + tb_has_codes

    if tb_codes:
        st.markdown('<div class="section-header">📅 Step B — Select Years</div>', unsafe_allow_html=True)
        TB_YEARS = list(range(2018, 2025))
        tb_years = sorted(st.multiselect("Year(s)", TB_YEARS, default=TB_YEARS, key="tb_y"))
        if not tb_years: st.warning("Select at least one year."); st.stop()

        def agg_annual(df, codes, years):
            sub = df[df["HS_6DG"].astype(int).isin(codes)]
            rows = []
            for y in years:
                vc, kc = f"{y} (Value in OMR)", f"{y} (Weight in KG)"
                rows.append({"Year": y,
                             "Value_OMR": sub[vc].sum() if vc in sub.columns else 0,
                             "Weight_KG": sub[kc].sum() if kc in sub.columns else 0})
            return pd.DataFrame(rows)

        def agg_country(df, codes, years):
            sub = df[df["HS_6DG"].astype(int).isin(codes)].copy()
            vcols = [f"{y} (Value in OMR)" for y in years if f"{y} (Value in OMR)" in sub.columns]
            if not vcols: return pd.DataFrame(columns=["COUNTRY","Total"])
            sub["Total"] = sub[vcols].sum(axis=1)
            return sub.groupby("COUNTRY")["Total"].sum().reset_index().sort_values("Total", ascending=False)

        ea = agg_annual(dfs["mat_exp"], tb_codes, tb_years) if has_hs6_exp else pd.DataFrame({"Year": tb_years,"Value_OMR":0,"Weight_KG":0})
        ia = agg_annual(dfs["mat_imp"], tb_codes, tb_years) if has_hs6_imp else pd.DataFrame({"Year": tb_years,"Value_OMR":0,"Weight_KG":0})
        tb = pd.merge(
            ea.rename(columns={"Value_OMR":"Exp_OMR","Weight_KG":"Exp_KG"}),
            ia.rename(columns={"Value_OMR":"Imp_OMR","Weight_KG":"Imp_KG"}),
            on="Year", how="outer"
        ).fillna(0).sort_values("Year")
        tb["Balance_OMR"] = tb["Exp_OMR"] - tb["Imp_OMR"]
        tb["Balance_KG"]  = tb["Exp_KG"]  - tb["Imp_KG"]
        tb["Year"] = tb["Year"].astype(int)

        st.markdown('<div class="section-header">📈 Step C — Trade Balance Chart</div>', unsafe_allow_html=True)
        tb_chart_data = {
            "years": tb["Year"].tolist(),
            "exp":   [round(v, 2) for v in tb["Exp_OMR"]],
            "imp":   [round(v, 2) for v in tb["Imp_OMR"]],
            "bal":   [round(v, 2) for v in tb["Balance_OMR"]],
        }
        tb_chart_json = json.dumps(tb_chart_data)
        tb_chart_html = (
            "<!DOCTYPE html><html><head>"
            "<script src='https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js'></script>"
            "<style>body{margin:0;background:transparent}.w{position:relative;width:100%;height:360px;padding:8px}</style>"
            "</head><body><div class='w'><canvas id='tb'></canvas></div><script>"
            "const d=" + tb_chart_json + ";"
            "new Chart(document.getElementById('tb'),{"
            "type:'line',"
            "data:{labels:d.years,datasets:["
            "{label:'Exports (OMR)',data:d.exp,borderColor:'#1d6fa4',borderWidth:2.5,pointRadius:5,fill:false,tension:0.3},"
            "{label:'Imports (OMR)',data:d.imp,borderColor:'#e07b00',borderWidth:2.5,pointRadius:5,fill:false,tension:0.3},"
            "{label:'Balance (OMR)',data:d.bal,borderColor:'#0d4f3c',borderWidth:2.5,borderDash:[6,3],pointRadius:5,fill:false,tension:0.3}"
            "]},"
            "options:{responsive:true,maintainAspectRatio:false,"
            "interaction:{mode:'index',intersect:false},"
            "plugins:{legend:{position:'top'},"
            "tooltip:{callbacks:{label:function(c){return c.dataset.label+': '+c.parsed.y.toLocaleString('en-US',{maximumFractionDigits:0})+' OMR';}}}},"
            "scales:{y:{ticks:{callback:function(v){return v.toLocaleString('en-US',{maximumFractionDigits:0});}}}}}});"
            "</script></body></html>"
        )
        st.components.v1.html(tb_chart_html, height=380)

        fmt = lambda v: f"{v:,.0f}"
        dtb = tb.copy()
        for col in ["Exp_OMR","Imp_OMR","Balance_OMR","Exp_KG","Imp_KG","Balance_KG"]: dtb[col] = dtb[col].apply(fmt)
        dtb["Year"] = dtb["Year"].astype(str)
        dtb = dtb.rename(columns={"Exp_OMR":"Exports (OMR)","Imp_OMR":"Imports (OMR)","Balance_OMR":"Balance (OMR)",
                                   "Exp_KG":"Exports (KG)","Imp_KG":"Imports (KG)","Balance_KG":"Balance (KG)"})
        st.dataframe(dtb, use_container_width=True, hide_index=True)

        st.markdown('<div class="section-header">🌍 Step D — Top 5 Trading Partners</div>', unsafe_allow_html=True)
        t5e_col, t5i_col = st.columns(2)
        with t5e_col:
            st.markdown("**📤 Top 5 Export Destinations**")
            if has_hs6_exp:
                te = agg_country(dfs["mat_exp"], tb_codes, tb_years).head(5)
                te["Total"] = te["Total"].apply(fmt)
                te = te.rename(columns={"COUNTRY":"Country","Total":"Total Exports (OMR)"})
                te.index = range(1, len(te)+1); st.dataframe(te, use_container_width=True)
        with t5i_col:
            st.markdown("**📥 Top 5 Import Origins**")
            if has_hs6_imp:
                ti = agg_country(dfs["mat_imp"], tb_codes, tb_years).head(5)
                ti["Total"] = ti["Total"].apply(fmt)
                ti = ti.rename(columns={"COUNTRY":"Country","Total":"Total Imports (OMR)"})
                ti.index = range(1, len(ti)+1); st.dataframe(ti, use_container_width=True)

        st.markdown('<div class="section-header">⬇️ Download Trade Balance</div>', unsafe_allow_html=True)
        def build_tb_xl():
            wb = Workbook(); wb.remove(wb.active)
            TBFILLS = {"Trade Balance":"1a3c5e","Top 5 Exports":"0d4f3c","Top 5 Imports":"5e1a1a",
                       "HS6 Exp Raw":"2e5fa3","HS6 Imp Raw":"a32e2e"}
            def ww(name, df):
                ws = wb.create_sheet(name)
                ws.append(list(df.columns))
                for r in df.itertuples(index=False): ws.append(list(r))
                for cell in ws[1]:
                    cell.fill = PatternFill("solid", fgColor=TBFILLS.get(name,"1a3c5e"))
                    cell.font = Font(bold=True, color="FFFFFF", size=10)
                    cell.alignment = Alignment(horizontal="center", wrap_text=True)
                ws.row_dimensions[1].height = 26
                for col in ws.columns:
                    ws.column_dimensions[get_column_letter(col[0].column)].width = min(
                        max(len(str(c.value) if c.value else "") + 3 for c in col), 42)
                ws.freeze_panes = "A2"

            ww("Trade Balance", tb.rename(columns={
                "Exp_OMR":"Exports (OMR)","Imp_OMR":"Imports (OMR)","Balance_OMR":"Balance (OMR)",
                "Exp_KG":"Exports (KG)","Imp_KG":"Imports (KG)","Balance_KG":"Balance (KG)"}))
            if has_hs6_exp:
                ww("Top 5 Exports", agg_country(dfs["mat_exp"], tb_codes, tb_years).head(5).rename(
                    columns={"COUNTRY":"Country","Total":"Total Exports (OMR)"}))
            if has_hs6_imp:
                ww("Top 5 Imports", agg_country(dfs["mat_imp"], tb_codes, tb_years).head(5).rename(
                    columns={"COUNTRY":"Country","Total":"Total Imports (OMR)"}))
            def raw_hs6(df):
                sub = df[df["HS_6DG"].astype(int).isin(tb_codes)].copy()
                base = ["HS_6DG","ENG_DESC","COUNTRY"]
                yc   = [f"{y} ({m})" for y in tb_years for m in ["Value in OMR","Weight in KG"]
                        if f"{y} ({m})" in sub.columns]
                return sub[[c for c in base + yc if c in sub.columns]]
            if has_hs6_exp: ww("HS6 Exp Raw", raw_hs6(dfs["mat_exp"]))
            if has_hs6_imp: ww("HS6 Imp Raw", raw_hs6(dfs["mat_imp"]))
            buf = io.BytesIO(); wb.save(buf); buf.seek(0); return buf

        dl_a, dl_b = st.columns([2, 1])
        with dl_a: tb_fn = st.text_input("File name", "Trade_Balance.xlsx", key="tb_fn")
        with dl_b:
            st.markdown("<br>", unsafe_allow_html=True)
            st.download_button("⬇️ Download Trade Balance Excel", build_tb_xl(), tb_fn,
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True, key="tb_dl")


# ══════════════════════════════════════════════════════════════════════════════
# SECTION C — MARKET PRICE MONITOR
# ══════════════════════════════════════════════════════════════════════════════
st.markdown("---")
st.markdown('<div class="main-header" style="font-size:1.5rem;">🏷️ Section C — Market Price Monitor</div>', unsafe_allow_html=True)

if not has_pricing:
    st.markdown('<div class="warn-box">⬆️ Upload the Pricing Data (HS Assigned) Excel file to use this section.</div>', unsafe_allow_html=True)
else:
    pr = dfs["pricing"]

    # ── Filters ───────────────────────────────────────────────────────────────
    st.markdown('<div class="section-header">🔎 Filters</div>', unsafe_allow_html=True)
    fc1, fc2, fc3 = st.columns(3)

    valid_hs = sorted([h for h in pr["HS_Code_Assign"].dropna().unique() if "FLAG" not in str(h)])
    with fc1:
        sel_hs = st.selectbox("HS Code (Category)", valid_hs)

    pr_hs = pr[pr["HS_Code_Assign"] == sel_hs].copy()

    with fc2:
        descs     = ["Show All"] + sorted(pr_hs["Description"].dropna().unique().tolist()) if "Description" in pr_hs.columns else ["Show All"]
        sel_desc  = st.selectbox("Specification (الوصف)", descs)

    with fc3:
        avail_yp  = sorted(pr_hs["Year"].dropna().unique().astype(int).tolist()) if "Year" in pr_hs.columns else []
        sel_yp    = st.multiselect("Year(s)", avail_yp, default=avail_yp)

    pr_f = pr_hs.copy()
    if sel_desc != "Show All" and "Description" in pr_f.columns:
        pr_f = pr_f[pr_f["Description"] == sel_desc]
    if sel_yp and "Year" in pr_f.columns:
        pr_f = pr_f[pr_f["Year"].isin(sel_yp)]
    pr_f = pr_f.dropna(subset=["Price"])

    if pr_f.empty:
        st.warning("No data for the selected filters.")
        st.stop()

    # ── Statistics ────────────────────────────────────────────────────────────
    prices   = pr_f["Price"]
    q1_v     = float(prices.quantile(0.25))
    q3_v     = float(prices.quantile(0.75))
    mean_v   = float(prices.mean())
    median_v = float(prices.median())
    std_v    = float(prices.std())
    iqr_v    = q3_v - q1_v
    lo_bound = q1_v - 1.5 * iqr_v
    hi_bound = q3_v + 1.5 * iqr_v
    avg_dev  = float((prices - mean_v).abs().mean())
    cv_v     = (std_v / mean_v * 100) if mean_v else 0

    # ── KPI Cards ──────────────────────────────────────────────────────────────
    st.markdown('<div class="section-header">📌 Summary Statistics</div>', unsafe_allow_html=True)
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    def kpi(col, lbl, val, suf=""):
        col.markdown(
            f'<div class="kpi-card"><div class="kpi-val">{val}{suf}</div>'
            f'<div class="kpi-lbl">{lbl}</div></div>',
            unsafe_allow_html=True
        )
    kpi(k1, "Mean Price (OMR)",    f"{mean_v:,.2f}")
    kpi(k2, "Median (OMR)",        f"{median_v:,.2f}")
    kpi(k3, "Q1 — Low Bound",      f"{q1_v:,.2f}")
    kpi(k4, "Q3 — High Bound",     f"{q3_v:,.2f}")
    kpi(k5, "Avg Deviation (OMR)", f"{avg_dev:,.2f}")
    kpi(k6, "Coeff. of Variation", f"{cv_v:.1f}", "%")

    # ── Classify rows ──────────────────────────────────────────────────────────
    def classify_price(p):
        if p < lo_bound or p > hi_bound: return "Outlier"
        elif p > q3_v:                   return "High Price (>Q3)"
        elif p < q1_v:                   return "Low Price (<Q1)"
        else:                            return "Market Range"

    pr_f = pr_f.copy()
    pr_f["Price_Cat"] = pr_f["Price"].apply(classify_price)
    pr_f["Is_Outlier"] = pr_f["Price_Cat"] == "Outlier"

    CAT_COLORS = {
        "High Price (>Q3)": "#ef4444",
        "Market Range":     "#3b82f6",
        "Low Price (<Q1)":  "#22c55e",
        "Outlier":          "#a855f7",
    }

    # ── Build scatter datasets as plain Python dicts (NO f-string for JS) ─────
    scatter_ds_list = []
    for cat_name, cat_color in CAT_COLORS.items():
        cat_rows = pr_f[pr_f["Price_Cat"] == cat_name]
        if cat_rows.empty:
            continue
        pts = []
        for _, row in cat_rows.iterrows():
            pts.append({
                "x":      str(row.get("Company", "Unknown")),
                "y":      float(row["Price"]),
                "gov":    str(row.get("Governorate", "")),
                "yr":     str(int(row["Year"])) if pd.notna(row.get("Year")) else "",
                "desc":   str(row.get("Description", "")),
                "period": str(row.get("Period", "")),
            })
        scatter_ds_list.append({
            "cat":   cat_name,
            "color": cat_color,
            "pts":   pts,
        })

    # Build national trend
    trend_df = pr_f.groupby("Year")["Price"].mean().reset_index().sort_values("Year")
    trend_years  = trend_df["Year"].astype(int).tolist()
    trend_prices = [round(float(v), 2) for v in trend_df["Price"].tolist()]

    # By governorate
    gov_df   = pr_f.groupby("Governorate")["Price"].mean().reset_index().sort_values("Price")
    gov_govs  = gov_df["Governorate"].tolist()
    gov_prices = [round(float(v), 2) for v in gov_df["Price"].tolist()]
    gov_min   = float(gov_df["Price"].min())
    gov_max   = float(gov_df["Price"].max())

    title_label = sel_hs + (" — " + sel_desc if sel_desc != "Show All" else "")

    # ── PRICE DISPERSION CHART ─────────────────────────────────────────────────
    st.markdown('<div class="section-header">📊 Price Dispersion — Each dot = one company transaction</div>', unsafe_allow_html=True)

    # Serialize all data to JSON strings first — then concatenate into JS
    scatter_json  = json.dumps(scatter_ds_list)
    mean_js       = str(round(mean_v, 4))
    q1_js         = str(round(q1_v, 4))
    q3_js         = str(round(q3_v, 4))
    title_js      = json.dumps(title_label)

    scatter_js = """
var scatterRaw = """ + scatter_json + """;
var meanVal   = """ + mean_js + """;
var q1Val     = """ + q1_js + """;
var q3Val     = """ + q3_js + """;
var titleStr  = """ + title_js + """;

// Collect all company names for x-axis categories
var allCompanies = [];
scatterRaw.forEach(function(ds) {
    ds.pts.forEach(function(p) {
        if (allCompanies.indexOf(p.x) === -1) allCompanies.push(p.x);
    });
});
allCompanies.sort();

// Build Chart.js datasets from scatter groups
var chartDs = scatterRaw.map(function(ds) {
    return {
        label: ds.cat,
        data: ds.pts.map(function(p) {
            return {x: p.x, y: p.y, gov: p.gov, yr: p.yr, desc: p.desc, period: p.period};
        }),
        backgroundColor: ds.color,
        pointRadius: 6,
        pointHoverRadius: 10,
        showLine: false,
        type: 'scatter',
        borderWidth: 1,
        borderColor: 'rgba(255,255,255,0.18)'
    };
});

// Add Q3, Mean, Q1 reference lines
var refLines = [
    {name: 'Q3 = ' + q3Val.toFixed(2), val: q3Val, color: '#ef4444'},
    {name: 'Mean = ' + meanVal.toFixed(2), val: meanVal, color: '#f59e0b'},
    {name: 'Q1 = ' + q1Val.toFixed(2), val: q1Val, color: '#22c55e'}
];
refLines.forEach(function(rl) {
    chartDs.push({
        label: rl.name,
        data: allCompanies.map(function(c) { return {x: c, y: rl.val}; }),
        borderColor: rl.color,
        borderWidth: 1.8,
        pointRadius: 0,
        type: 'line',
        fill: false,
        tension: 0,
        showLine: true
    });
});

new Chart(document.getElementById('scChart'), {
    type: 'scatter',
    data: {datasets: chartDs},
    options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
            x: {
                type: 'category',
                labels: allCompanies,
                ticks: {color: '#94a3b8', maxRotation: 50, font: {size: 9}},
                grid: {color: 'rgba(255,255,255,0.05)'}
            },
            y: {
                ticks: {
                    color: '#94a3b8',
                    callback: function(v) { return v.toLocaleString('en-US', {maximumFractionDigits: 2}); }
                },
                grid: {color: 'rgba(255,255,255,0.08)'}
            }
        },
        plugins: {
            legend: {
                position: 'right',
                labels: {color: '#e2e8f0', boxWidth: 10, font: {size: 11}}
            },
            tooltip: {
                callbacks: {
                    title: function(items) { return items[0].raw.x || ''; },
                    label: function(item) {
                        var r = item.raw;
                        if (r.gov !== undefined) {
                            return [
                                'Price: ' + r.y + ' OMR',
                                'Governorate: ' + r.gov,
                                'Year: ' + r.yr,
                                'Period: ' + r.period,
                                'Spec: ' + r.desc
                            ];
                        }
                        return item.dataset.label + ': ' + r.y;
                    }
                },
                backgroundColor: '#1e293b',
                titleColor: '#f8fafc',
                bodyColor: '#cbd5e1',
                borderColor: '#334155',
                borderWidth: 1
            }
        }
    }
});
"""

    scatter_html = (
        "<!DOCTYPE html><html><head>"
        "<script src='https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js'></script>"
        "<style>"
        "body{margin:0;background:#0b1120;font-family:'Segoe UI',Arial,sans-serif;color:#e2e8f0}"
        "h3{margin:12px 16px 3px;font-size:15px;font-weight:700;color:#7dd3fc;letter-spacing:.3px}"
        "p.sub{margin:0 16px 8px;font-size:11.5px;color:#64748b}"
        ".wrap{position:relative;height:560px;padding:8px 14px 14px}"
        "</style></head><body>"
        "<h3>📊 Price Dispersion — " + title_label.replace("'", "&#39;") + "</h3>"
        "<p class='sub'>Each dot = one company transaction &nbsp;·&nbsp; Hover for details</p>"
        "<div class='wrap'><canvas id='scChart'></canvas></div>"
        "<script>" + scatter_js + "</script>"
        "</body></html>"
    )
    st.components.v1.html(scatter_html, height=620)

    # ── OUTLIER COMPANIES TABLE ────────────────────────────────────────────────
    st.markdown('<div class="section-header">⚠️ Outlier Companies — Outside IQR Bounds</div>', unsafe_allow_html=True)
    st.caption(f"IQR bounds: Low = {lo_bound:,.2f} OMR · High = {hi_bound:,.2f} OMR")

    outliers_df = pr_f[pr_f["Is_Outlier"]].copy()
    if outliers_df.empty:
        st.success("✅ No statistical outliers detected for the current selection.")
    else:
        hi_out = outliers_df[outliers_df["Price"] > hi_bound].sort_values("Price", ascending=False)
        lo_out = outliers_df[outliers_df["Price"] < lo_bound].sort_values("Price")

        show_cols = [c for c in ["Company","Governorate","Year","Period","Price","Description","Price_Cat"] if c in pr_f.columns]

        oc1, oc2 = st.columns(2)
        with oc1:
            st.markdown(f"**🔴 High Outliers — above {hi_bound:,.2f} OMR** ({len(hi_out)} records)")
            if not hi_out.empty:
                disp = hi_out[show_cols].copy()
                disp["Price"] = disp["Price"].apply(lambda x: f"{x:,.2f} OMR")
                disp.index = range(1, len(disp)+1)
                st.dataframe(disp, use_container_width=True)
            else:
                st.info("None found.")
        with oc2:
            st.markdown(f"**🟢 Low Outliers — below {lo_bound:,.2f} OMR** ({len(lo_out)} records)")
            if not lo_out.empty:
                disp = lo_out[show_cols].copy()
                disp["Price"] = disp["Price"].apply(lambda x: f"{x:,.2f} OMR")
                disp.index = range(1, len(disp)+1)
                st.dataframe(disp, use_container_width=True)
            else:
                st.info("None found.")

    # ── AVERAGE DEVIATION TABLE ────────────────────────────────────────────────
    st.markdown('<div class="section-header">📉 Average Deviation from National Mean — by Governorate & Year</div>', unsafe_allow_html=True)
    dev_df = pr_f.copy()
    dev_df["Deviation"]     = dev_df["Price"] - mean_v
    dev_df["Abs_Deviation"] = dev_df["Deviation"].abs()
    dev_sum = dev_df.groupby(["Governorate","Year"]).agg(
        Avg_Price        = ("Price",         "mean"),
        Avg_Deviation    = ("Deviation",     "mean"),
        Avg_Abs_Dev      = ("Abs_Deviation", "mean"),
        N                = ("Price",         "count")
    ).reset_index()
    dev_sum["Avg_Price"]     = dev_sum["Avg_Price"].round(2)
    dev_sum["Avg_Deviation"] = dev_sum["Avg_Deviation"].round(2)
    dev_sum["Avg_Abs_Dev"]   = dev_sum["Avg_Abs_Dev"].round(2)
    dev_sum = dev_sum.rename(columns={"Avg_Price":"Avg Price (OMR)","Avg_Deviation":"Deviation from Mean",
                                       "Avg_Abs_Dev":"Abs Deviation","N":"# Records"})
    st.dataframe(dev_sum.sort_values(["Governorate","Year"]), use_container_width=True, hide_index=True)

    # ── NATIONAL TREND CHART ───────────────────────────────────────────────────
    st.markdown('<div class="section-header">📈 National Average Price Trend</div>', unsafe_allow_html=True)

    trend_years_json  = json.dumps(trend_years)
    trend_prices_json = json.dumps(trend_prices)

    trend_js = (
        "var ty = " + trend_years_json + ";"
        "var tp = " + trend_prices_json + ";"
        "new Chart(document.getElementById('trChart'), {"
        "  type: 'line',"
        "  data: {labels: ty, datasets: [{"
        "    label: 'Avg Price (OMR)',"
        "    data: tp,"
        "    borderColor: '#38bdf8',"
        "    backgroundColor: 'rgba(56,189,248,0.15)',"
        "    borderWidth: 3, pointRadius: 8, pointHoverRadius: 11,"
        "    pointBackgroundColor: '#38bdf8', pointBorderColor: '#0b1120', pointBorderWidth: 2,"
        "    fill: true, tension: 0.35"
        "  }]},"
        "  options: {"
        "    responsive: true, maintainAspectRatio: false,"
        "    scales: {"
        "      x: {ticks: {color: '#94a3b8', font: {size:12}}, grid: {color: 'rgba(255,255,255,0.05)'}},"
        "      y: {ticks: {color: '#94a3b8', font:{size:12}, callback: function(v){return v.toFixed(2)+' OMR';}},"
        "          grid: {color: 'rgba(255,255,255,0.07)'}}"
        "    },"
        "    plugins: {"
        "      legend: {labels: {color: '#cbd5e1', font:{size:13}}},"
        "      tooltip: {callbacks: {label: function(c){return '  '+c.parsed.y.toFixed(2)+' OMR';}}},"
        "      datalabels: false"
        "    }"
        "  }"
        "});"
    )
    trend_html = (
        "<!DOCTYPE html><html><head>"
        "<script src='https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js'></script>"
        "<style>"
        "body{margin:0;background:#0b1120;font-family:'Segoe UI',Arial}"
        "h3{margin:12px 16px 4px;font-size:14px;font-weight:700;color:#7dd3fc}"
        ".w{position:relative;width:100%;height:340px;padding:8px 14px 14px}"
        "</style>"
        "</head><body>"
        "<h3>📈 National Average Price Trend</h3>"
        "<div class='w'><canvas id='trChart'></canvas></div>"
        "<script>" + trend_js + "</script>"
        "</body></html>"
    )
    st.components.v1.html(trend_html, height=380)

    # ── PRICING BY GOVERNORATE CHART ───────────────────────────────────────────
    st.markdown('<div class="section-header">🗺️ Average Pricing by Governorate</div>', unsafe_allow_html=True)

    gov_govs_json   = json.dumps(gov_govs)
    gov_prices_json = json.dumps(gov_prices)

    gov_js_data = (
        "var gg = " + gov_govs_json + ";"
        "var gp = " + gov_prices_json + ";"
    )

    gov_js_logic = """
var PALETTE = [
  '#06b6d4','#f59e0b','#10b981','#f43f5e','#8b5cf6',
  '#3b82f6','#ec4899','#84cc16','#fb923c','#14b8a6',
  '#a855f7','#22d3ee'
];

var barBg     = gp.map(function(p, i) { return PALETTE[i % PALETTE.length] + 'bb'; });
var barBorder = gp.map(function(p, i) { return PALETTE[i % PALETTE.length]; });

new Chart(document.getElementById('gvChart'), {
  type: 'bar',
  data: {
    labels: gg,
    datasets: [{
      label: 'Avg Price (OMR)',
      data: gp,
      backgroundColor: barBg,
      borderColor: barBorder,
      borderWidth: 2.5,
      borderRadius: 10,
      borderSkipped: false
    }]
  },
  options: {
    responsive: true,
    maintainAspectRatio: false,
    scales: {
      x: {
        ticks: { color: '#cbd5e1', font: { size: 12 } },
        grid:  { color: 'rgba(255,255,255,0.04)' }
      },
      y: {
        ticks: {
          color: '#94a3b8',
          font:  { size: 12 },
          callback: function(v) { return v.toFixed(2) + ' OMR'; }
        },
        grid: { color: 'rgba(255,255,255,0.07)' }
      }
    },
    plugins: {
      legend: { display: false },
      tooltip: {
        callbacks: {
          title: function(items) { return items[0].label; },
          label: function(c)     { return '  Avg Price: ' + c.parsed.y.toFixed(2) + ' OMR'; }
        },
        backgroundColor: '#1e293b',
        titleColor:       '#f1f5f9',
        bodyColor:        '#94a3b8',
        borderColor:      '#334155',
        borderWidth:      1
      }
    }
  }
});
"""

    gov_html = (
        "<!DOCTYPE html><html><head>"
        "<script src='https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js'></script>"
        "<style>"
        "body { margin:0; background:#0b1120; font-family:'Segoe UI',Arial,sans-serif; }"
        "h3   { margin:12px 16px 4px; font-size:15px; font-weight:700; color:#7dd3fc; }"
        "p.sub{ margin:0 16px 10px; font-size:11.5px; color:#64748b; }"
        ".w   { position:relative; width:100%; height:390px; padding:10px 16px 16px; }"
        "</style>"
        "</head><body>"
        "<h3>🗺️ Average Price by Governorate</h3>"
        "<p class='sub'>Each bar has a unique color · Sorted low → high</p>"
        "<div class='w'><canvas id='gvChart'></canvas></div>"
        "<script>"
        + gov_js_data
        + gov_js_logic
        + "</script>"
        "</body></html>"
    )
    st.components.v1.html(gov_html, height=450)

    # ── EXPORT OPTIONS ─────────────────────────────────────────────────────────
    st.markdown('<div class="section-header">⬇️ Export Options</div>', unsafe_allow_html=True)
    exp_c1, exp_c2 = st.columns(2)

    # ── Option 1: Excel ────────────────────────────────────────────────────────
    with exp_c1:
        st.markdown("**📊 Export as Excel (data + embedded charts)**")

        def build_price_excel():
            wb = Workbook(); wb.remove(wb.active)
            PFILLS = {
                "Raw Data":        "0f2744",
                "Outliers":        "7a0000",
                "Deviation":       "0d4f3c",
                "National Trend":  "0a3d62",
                "By Governorate":  "4a235a",
            }
            def pw(name, df):
                ws = wb.create_sheet(name)
                ws.append(list(df.columns))
                for r in df.itertuples(index=False): ws.append(list(r))
                for cell in ws[1]:
                    cell.fill = PatternFill("solid", fgColor=PFILLS.get(name,"0f2744"))
                    cell.font = Font(bold=True, color="FFFFFF", size=10)
                    cell.alignment = Alignment(horizontal="center", wrap_text=True)
                ws.row_dimensions[1].height = 26
                for col in ws.columns:
                    ws.column_dimensions[get_column_letter(col[0].column)].width = min(
                        max(len(str(c.value) if c.value else "") + 3 for c in col), 40)
                ws.freeze_panes = "A2"
                return ws

            raw_cols = [c for c in ["Company","Governorate","Year","Period","Description","Price","Price_Cat","Is_Outlier"] if c in pr_f.columns]
            pw("Raw Data", pr_f[raw_cols])

            if not outliers_df.empty:
                out_cols = [c for c in ["Company","Governorate","Year","Period","Price","Price_Cat","Description"] if c in outliers_df.columns]
                pw("Outliers", outliers_df[out_cols])

            pw("Deviation", dev_sum)

            # Trend sheet + line chart
            ws_tr = pw("National Trend", trend_df.rename(columns={"Year":"Year","Price":"Avg Price (OMR)"}))
            n_tr  = len(trend_df) + 1
            lc = LineChart()
            lc.title  = "National Average Price Trend"
            lc.style  = 10; lc.width = 26; lc.height = 14
            lc.add_data(Reference(ws_tr, min_col=2, min_row=1, max_row=n_tr), titles_from_data=True)
            lc.set_categories(Reference(ws_tr, min_col=1, min_row=2, max_row=n_tr))
            for s in lc.series: s.smooth = True
            ws_tr.add_chart(lc, "D2")

            # Governorate sheet + bar chart
            ws_gv = pw("By Governorate", gov_df.rename(columns={"Governorate":"Governorate","Price":"Avg Price (OMR)"}))
            n_gv  = len(gov_df) + 1
            bc = BarChart()
            bc.type = "col"; bc.grouping = "clustered"
            bc.title = "Average Price by Governorate"
            bc.style = 10; bc.width = 24; bc.height = 14
            bc.add_data(Reference(ws_gv, min_col=2, min_row=1, max_row=n_gv), titles_from_data=True)
            bc.set_categories(Reference(ws_gv, min_col=1, min_row=2, max_row=n_gv))
            ws_gv.add_chart(bc, "D2")

            buf = io.BytesIO(); wb.save(buf); buf.seek(0); return buf

        safe_hs  = sel_hs.replace("/","_").replace(" ","_")
        pr_fn    = st.text_input("Excel file name", f"Price_Monitor_{safe_hs}.xlsx", key="pr_fn")
        st.download_button(
            "⬇️ Download Excel + Charts",
            build_price_excel(), pr_fn,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True, key="pr_xl_dl"
        )

    # ── Option 2: PNG via HTML download page ───────────────────────────────────
    with exp_c2:
        st.markdown("**🖼️ Export Charts as PNG**")
        st.markdown('<div class="info-box">Opens a page with <b>Download PNG</b> buttons for each chart. Right-click any chart → Save Image As, or use the buttons.</div>', unsafe_allow_html=True)

        trend_years_j2  = json.dumps(trend_years)
        trend_prices_j2 = json.dumps(trend_prices)
        gov_govs_j2     = json.dumps(gov_govs)
        gov_prices_j2   = json.dumps(gov_prices)
        scatter_j2      = json.dumps(scatter_ds_list)
        q1_j2  = str(round(q1_v, 4))
        q3_j2  = str(round(q3_v, 4))
        mean_j2 = str(round(mean_v, 4))
        gmin_j2 = str(round(gov_min, 4))
        gmax_j2 = str(round(gov_max, 4))

        png_page_js = (
            "var ty=" + trend_years_j2 + ";"
            "var tp=" + trend_prices_j2 + ";"
            "var gg=" + gov_govs_j2 + ";"
            "var gp=" + gov_prices_j2 + ";"
            "var sd=" + scatter_j2 + ";"
            "var q1=" + q1_j2 + ";"
            "var q3=" + q3_j2 + ";"
            "var mn=" + mean_j2 + ";"
            "function dlc(id,name){"
            "  var a=document.createElement('a');"
            "  a.href=document.getElementById(id).toDataURL('image/png');"
            "  a.download=name+'.png'; a.click();"
            "}"
            "var PALETTE2=['#06b6d4','#f59e0b','#10b981','#f43f5e','#8b5cf6',"
            "'#3b82f6','#ec4899','#84cc16','#fb923c','#14b8a6','#a855f7','#22d3ee'];"
            "var bc2=gp.map(function(p,i){return PALETTE2[i%PALETTE2.length]+'cc';});"
            "var brd2=gp.map(function(p,i){return PALETTE2[i%PALETTE2.length];});"
            # Trend
            "new Chart(document.getElementById('c1'),{type:'line',"
            "data:{labels:ty,datasets:[{label:'Avg Price (OMR)',data:tp,"
            "borderColor:'#38bdf8',backgroundColor:'rgba(56,189,248,0.13)',"
            "borderWidth:3,pointRadius:7,pointBackgroundColor:'#38bdf8',"
            "pointBorderColor:'#0b1120',pointBorderWidth:2,fill:true,tension:0.35}]},"
            "options:{responsive:true,plugins:{legend:{labels:{color:'#e2e8f0'}}},"
            "scales:{x:{ticks:{color:'#94a3b8'}},y:{ticks:{color:'#94a3b8'}}}}});"
            # Governorate
            "new Chart(document.getElementById('c2'),{type:'bar',"
            "data:{labels:gg,datasets:[{label:'Avg Price',data:gp,"
            "backgroundColor:bc2,borderColor:brd2,borderWidth:2,borderRadius:7,borderSkipped:false}]},"
            "options:{responsive:true,plugins:{legend:{display:false}},"
            "scales:{x:{ticks:{color:'#94a3b8'}},y:{ticks:{color:'#94a3b8'}}}}});"
            # Scatter
            "var allC=[];"
            "sd.forEach(function(ds){ds.pts.forEach(function(p){if(allC.indexOf(p.x)===-1)allC.push(p.x);});});"
            "allC.sort();"
            "var sds=sd.map(function(ds){"
            "  return {label:ds.cat,data:ds.pts.map(function(p){return {x:p.x,y:p.y};}),backgroundColor:ds.color,pointRadius:4,type:'scatter',showLine:false};"
            "});"
            "[['Q3',q3,'#ef4444'],['Mean',mn,'#f59e0b'],['Q1',q1,'#22c55e']].forEach(function(rl){"
            "  sds.push({label:rl[0]+' '+rl[1].toFixed(2),data:allC.map(function(c){return{x:c,y:rl[1]};}),borderColor:rl[2],borderWidth:1.5,pointRadius:0,type:'line',fill:false,tension:0});"
            "});"
            "new Chart(document.getElementById('c3'),{type:'scatter',"
            "data:{datasets:sds},"
            "options:{responsive:true,"
            "scales:{x:{type:'category',labels:allC,ticks:{color:'#94a3b8',maxRotation:45,font:{size:8}}},y:{ticks:{color:'#94a3b8'}}},"
            "plugins:{legend:{position:'right',labels:{color:'#e2e8f0',boxWidth:8}}}}});"
        )

        safe_hs2 = sel_hs.replace("/","_").replace(" ","_")
        png_html = (
            "<!DOCTYPE html><html><head><meta charset='UTF-8'>"
            "<script src='https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js'></script>"
            "<style>"
            "body{margin:0;padding:16px;background:#0f172a;font-family:Arial;color:#e2e8f0}"
            "h2{color:#38bdf8;font-size:15px}"
            ".card{background:#1e293b;border-radius:10px;padding:16px;margin-bottom:18px}"
            ".btn{margin-top:10px;padding:7px 16px;background:#1d6fa4;color:#fff;border:none;border-radius:6px;cursor:pointer;font-size:13px}"
            ".btn:hover{background:#2e7bcf}"
            "</style></head><body>"
            "<h2>📊 Price Monitor Export — " + title_label.replace("'","&#39;") + "</h2>"
            "<div class='card'><b>National Average Price Trend</b>"
            "<canvas id='c1' height='100'></canvas>"
            "<br><button class='btn' onclick=\"dlc('c1','trend_" + safe_hs2 + "')\">⬇️ Download PNG</button></div>"
            "<div class='card'><b>Average Price by Governorate</b>"
            "<canvas id='c2' height='100'></canvas>"
            "<br><button class='btn' onclick=\"dlc('c2','gov_" + safe_hs2 + "')\">⬇️ Download PNG</button></div>"
            "<div class='card'><b>Price Dispersion</b>"
            "<canvas id='c3' height='160'></canvas>"
            "<br><button class='btn' onclick=\"dlc('c3','scatter_" + safe_hs2 + "')\">⬇️ Download PNG</button></div>"
            "<script>" + png_page_js + "</script>"
            "</body></html>"
        )

        b64_page = base64.b64encode(png_html.encode("utf-8")).decode()
        st.markdown(
            "<a href='data:text/html;base64," + b64_page + "' "
            "download='price_charts_" + safe_hs2 + ".html' target='_blank'>"
            "<button style='width:100%;padding:0.6rem;background:#0f2744;color:#fff;"
            "border:2px solid #1d6fa4;border-radius:8px;font-size:0.9rem;cursor:pointer;font-weight:600;'>"
            "🖼️ Open Charts Page → Download as PNG"
            "</button></a>",
            unsafe_allow_html=True
        )
        st.caption("Opens an HTML page with individual Download PNG buttons for each chart.")

# ── Footer ────────────────────────────────────────────────────────────────────
st.markdown("---")
st.caption("Trade & Price Monitor · Upload via ZIP or individual files · Filter, analyze, and export.")
