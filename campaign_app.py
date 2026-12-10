import io
import pandas as pd, streamlit as st, openpyxl
import campaign_engine as ce

st.set_page_config(page_title="DBC Lazada Campaign Joining", layout="wide")
st.title("DBC – Lazada Campaign Joining")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@st.cache_data(show_spinner=False)
def load(raw: bytes, data_only: bool):
    return openpyxl.load_workbook(io.BytesIO(raw), data_only=data_only)


def pick(label, options: dict, default_letter, col, allow_none=False):
    labels = (["(none)"] if allow_none else []) + list(options)
    idx = next((i for i, l in enumerate(labels) if options.get(l) == default_letter), 0)
    choice = col.selectbox(label, labels, index=idx)
    return None if choice == "(none)" else options[choice]


def sheet_pick(label, sheets, keywords, col, allow_none=False):
    """Selectbox of sheet names, preselecting the first sheet whose name contains one of the keywords."""
    labels = (["(none)"] if allow_none else []) + sheets
    idx = 0
    for kw in keywords:
        hit = next((i for i, s in enumerate(labels) if kw in s.lower()), None)
        if hit is not None:
            idx = hit; break
    choice = col.selectbox(label, labels, index=idx)
    return None if choice == "(none)" else choice


# ------------------------------------------------------------------ 1. files
st.header("1. Files")
f1, f2 = st.columns(2)
main_file = f1.file_uploader("Campaign file (sheet with the Seller SKUs; may also hold the masterfile / exclude sheets)", type=["xlsx"])
ref_file = f2.file_uploader("Masterfile – optional, leave empty to use a sheet in the campaign file", type=["xlsx"])
if not main_file:
    st.info("Upload the campaign file to start."); st.stop()
raw = main_file.getvalue()
wb = load(raw, False)                 # campaign + exclusion sheets (values as typed)
wb_v = load(raw, True)
ref_wb = load(ref_file.getvalue(), True) if ref_file else wb_v
ref_label = ref_file.name if ref_file else "campaign file"

# ------------------------------------------------------------------ 2. sheets
st.header("2. Sheets")
vis = [s for s in wb.sheetnames if wb[s].sheet_state == "visible"]
ref_vis = [s for s in ref_wb.sheetnames if ref_wb[s].sheet_state == "visible"]
a, b, c, d = st.columns(4)
sc_name = a.selectbox("Campaign sheet", vis, index=0)
ref_name = sheet_pick(f"Masterfile sheet ({ref_label})", ref_vis, ["masterfile", "processresult"], b)
ex_name = sheet_pick("Exclude sheet (full SKUs)", vis, ["exclude"], c, allow_none=True)
sch_name = sheet_pick("Exclude-school sheet (parent SKUs)", vis, ["scholl", "school"], d, allow_none=True)
sc_ws, ref_ws = wb_v[sc_name], ref_wb[ref_name]
ex_ws = wb_v[ex_name] if ex_name else None
sch_ws = wb_v[sch_name] if sch_name else None

# ------------------------------------------------------------------ 3. columns
st.header("3. Columns")
st.subheader("Campaign sheet")
h1, c1, c2, c3 = st.columns(4)
sc_hdr = h1.number_input("Header row", 1, 20, 1, key="sc_h")
sc_opts = ce.col_options(sc_ws, int(sc_hdr))
sc_sku = pick("Seller SKU", sc_opts, "A", c1)
sc_camp = pick("Campaign Price (column to fill)", sc_opts, "G", c2)
sc_reco = pick("Recommended Price", sc_opts, "J", c3)

st.subheader("Masterfile")
h2, m1, m2, m3 = st.columns(4)
ref_hdr = h2.number_input("Header row", 1, 20, 1, key="ref_h")
ref_opts = ce.col_options(ref_ws, int(ref_hdr))
ref_key = pick("SKU reference column (SKU colour)", ref_opts, "A", m1)
ref_status = pick("Lazada status column", ref_opts, "AE", m2, allow_none=True)
ref_srp = pick("SRP column", ref_opts, "P", m3)
_vals = ce.status_values(ref_ws, int(ref_hdr), ref_status)
remove_value = st.multiselect("Status value(s) that mean REMOVE", _vals,
                              default=[v for v in _vals if v.lower() == "remove"], disabled=not ref_status)

st.subheader("Exclusion sheets")
e1, e2, e3, e4 = st.columns(4)
ex_hdr = e1.number_input("Exclude: header row", 1, 20, 1, key="ex_h")
ex_col = pick("Exclude: SKU column", ce.col_options(ex_ws, int(ex_hdr)), "A", e2) if ex_ws else None
sch_hdr = e3.number_input("Exclude-school: header row", 1, 20, 1, key="sch_h")
sch_col = pick("Exclude-school: parent SKU column", ce.col_options(sch_ws, int(sch_hdr)), "A", e4) if sch_ws else None

with st.expander("Rules and labels"):
    p1, p2 = st.columns(2)
    parts = p1.number_input("Parent SKU = first N parts of the SKU (S27-38173-BZ065-05 → N=2: S27-38173)", 1, 4, 2)
    clear = p2.checkbox("Clear existing Campaign Price on rows that don't JOIN", True)
    l1, l2, l3, l4 = st.columns(4)
    lbl_remove = l1.text_input("Remark: status = remove", "REMOVE")
    lbl_exclude = l2.text_input("Remark: on an exclusion list", "EXCLUDE")
    lbl_join = l3.text_input("Remark: eligible", "JOIN")
    lbl_rdh = l4.text_input("Remark: not eligible", "RDH")

cfg = ce.Config(sc_header_row=int(sc_hdr), sc_sku=sc_sku, sc_camp=sc_camp, sc_reco=sc_reco,
                ref_header_row=int(ref_hdr), ref_key=ref_key, ref_status=ref_status, ref_srp=ref_srp,
                remove_value=tuple(remove_value), ex_header_row=int(ex_hdr), ex_col=ex_col,
                sch_header_row=int(sch_hdr), sch_col=sch_col, parent_parts=int(parts),
                lbl_remove=lbl_remove.strip() or "REMOVE", lbl_exclude=lbl_exclude.strip() or "EXCLUDE",
                lbl_join=lbl_join.strip() or "JOIN", lbl_rdh=lbl_rdh.strip() or "RDH", clear_other_prices=clear)

# ------------------------------------------------------------------ 4. mapping check
st.header("4. Check the mapping")
rng = range(int(ref_hdr) + 1, int(ref_hdr) + 6)
st.caption("First 5 masterfile rows with the selected columns:")
st.dataframe(pd.DataFrame({"SKU colour": [ref_ws[f"{ref_key}{r}"].value for r in rng],
                           "Status": [ref_ws[f"{ref_status}{r}"].value if ref_status else None for r in rng],
                           "SRP": [ref_ws[f"{ref_srp}{r}"].value for r in rng]}), hide_index=True, width="stretch")
try:
    res = ce.process(sc_ws, ref_ws, ex_ws, sch_ws, cfg)
except Exception as e:
    st.error(f"Could not process with this mapping: {e}"); st.stop()

m1_, m2_, m3_, m4_ = st.columns(4)
m1_.metric("Campaign rows", f"{len(res):,}")
m2_.metric("Matched to the masterfile", f"{int(res['found'].sum()):,}")
m3_.metric("On the exclude list", f"{int(res['ex'].sum()):,}")
m4_.metric("On the exclude-school list", f"{int(res['sch'].sum()):,}")
if res["found"].mean() < 0.5:
    st.error("Fewer than half of the rows matched – check the SKU reference column / sheet.")
if res["upper"].isna().all():
    st.error("Could not read a price limit from the Recommended Price column – check the column.")
elif res["upper"].isna().any():
    st.warning(f"{int(res['upper'].isna().sum()):,} rows have a Recommended Price that could not be read.")

# ------------------------------------------------------------------ 5. results
st.header("5. Results")
labels = cfg.labels()
counts = res["remarks"].value_counts().reindex(labels).fillna(0).astype(int)
for col, (k, v) in zip(st.columns(len(counts)), counts.items()):
    col.metric(k, f"{v:,}")
dups = res[res.duplicated("sku", keep=False)]
if len(dups):
    st.warning(f"{dups['sku'].nunique()} Seller SKUs appear more than once ({len(dups)} rows).")
tabs = st.tabs(["All"] + labels + ["Duplicates"])
show = ["row", "sku", "key", "parent", "status", "srp", "reco", "upper", "ex", "sch", "eligible", "remarks"]
for tab, f in zip(tabs, [None] + labels + ["dup"]):
    with tab:
        dd = dups if f == "dup" else res if f is None else res[res["remarks"] == f]
        st.dataframe(dd, column_order=show, hide_index=True, width="stretch")

# ------------------------------------------------------------------ 6. downloads
st.header("6. Download")
n_join = int((res["remarks"] == cfg.lbl_join).sum())
st.caption(f"Campaign Price (column {sc_camp}) is filled with the SRP on the {n_join:,} {cfg.lbl_join} rows.")
base = main_file.name.replace(".xlsx", "")
st.download_button("Download working file (all sheets + analysis columns + Campaign Price)",
                   ce.write_working_file(openpyxl.load_workbook(io.BytesIO(raw)), sc_name, res, cfg),
                   file_name=f"{base}_FILLED.xlsx", mime=XLSX)
o1, o2 = st.columns(2)
only_join = o1.checkbox(f"Clean upload file: keep only {cfg.lbl_join} rows", False)
o2.download_button("Download clean upload file (campaign sheet only, original columns)",
                   ce.upload_file(raw, sc_name, res, cfg, only_join),
                   file_name=f"{base}_UPLOAD.xlsx", mime=XLSX)
