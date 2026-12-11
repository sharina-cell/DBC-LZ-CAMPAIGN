import io
import pandas as pd, streamlit as st, openpyxl
from openpyxl.utils import get_column_letter as cl, column_index_from_string as ci
import shopee_campaign_engine as se
from campaign_ui import load, pick, sheet_pick

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@st.cache_data(show_spinner="Combining the SC report files…")
def combine_cached(files: tuple, sc_last_col: str):
    cfg = se.Config(sc_last_col=sc_last_col)
    return se.combine_sc(list(files), cfg)


def render():
    # ---------------------------------------------------------------- 1. files
    st.header("1. Files")
    f1, f2, f3 = st.columns(3)
    sc_files = f1.file_uploader("SC report – the ZIP of split files (or one or more .xlsx)", type=["zip", "xlsx"],
                                accept_multiple_files=True, key="shc_sc")
    lists_file = f2.file_uploader("Masterfile + exclusion lists workbook – optional if a single .xlsx SC report already contains "
                                  "those sheets", type=["xlsx"], key="shc_lists")
    camp_file = f3.file_uploader("Campaign file (Shopee nomination sheet)", type=["xlsx"], key="shc_camp")
    if not sc_files:
        st.info("Upload the SC report to start."); st.stop()
    sc_inputs = tuple((f.name, f.getvalue()) for f in sc_files)

    if lists_file:
        lists_raw, lists_label = lists_file.getvalue(), lists_file.name
    else:
        xl = [t for t in sc_inputs if t[0].lower().endswith(".xlsx")]
        if len(xl) == 1 and len(sc_inputs) == 1:
            lists_raw, lists_label = xl[0][1], xl[0][0]
        else:
            st.info("Upload the masterfile + exclusion lists workbook to continue."); st.stop()
    lists_wb = load(lists_raw, True)

    # ---------------------------------------------------------------- 2. combine
    st.header("2. SC report")
    last_letters = [cl(i) for i in range(10, 27)]
    last_col = st.selectbox("Last original column of the SC report ('Fail Reason'; columns to the right are ignored)",
                            last_letters, index=last_letters.index("O"))
    try:
        comb = combine_cached(sc_inputs, last_col)
    except Exception as e:
        st.error(str(e)); st.stop()
    st.dataframe(pd.DataFrame(comb.notes).rename(columns={"file": "File", "rows": "Rows", "status": "Result"}),
                 hide_index=True, width="stretch")
    st.metric("Combined SC rows", f"{len(comb.rows):,}")
    disp = [("" if v is None else str(v)) for v in comb.header_rows[-1]]
    sc_opts = {f"{cl(i + 1)} - {h[:40]}" if h else cl(i + 1): cl(i + 1) for i, h in enumerate(disp)}

    # ---------------------------------------------------------------- 3. sheets
    st.header("3. Sheets")
    vis = [s for s in lists_wb.sheetnames if lists_wb[s].sheet_state == "visible"]
    a, b, c = st.columns(3)
    ref_name = sheet_pick(f"Masterfile sheet ({lists_label})", vis, ["masterfile", "processresult"], a)
    ex_name = sheet_pick("Exclude sheet (full SKUs)", vis, ["exclude"], b, allow_none=True)
    sch_name = sheet_pick("Exclude-school sheet (parent SKUs)", vis, ["scholl", "school"], c, allow_none=True)
    ref_ws = lists_wb[ref_name]
    ex_ws = lists_wb[ex_name] if ex_name else None
    sch_ws = lists_wb[sch_name] if sch_name else None

    # ---------------------------------------------------------------- 4. columns
    st.header("4. Columns")
    with st.expander("SC report columns (defaults match the standard Shopee mass-update export)"):
        s1, s2, s3, s4 = st.columns(4)
        sc_pid = pick("Product ID", sc_opts, "A", s1)
        sc_vid = pick("Variation ID", sc_opts, "C", s2)
        sc_parent = pick("Parent SKU", sc_opts, "E", s3)
        sc_sku = pick("SKU", sc_opts, "F", s4)

    st.subheader("Masterfile")
    h1, m1, m2, m3 = st.columns(4)
    ref_hdr = h1.number_input("Header row", 1, 20, 1, key="shc_ref_h")
    ref_opts = se.col_options(ref_ws, int(ref_hdr))
    ref_key = pick("SKU reference column (SKU colour)", ref_opts, "A", m1)
    ref_status = pick("Status column", ref_opts, "R", m2, allow_none=True)
    ref_srp = pick("SRP column", ref_opts, "T", m3)
    _vals = se.status_values(ref_ws, int(ref_hdr), ref_status)
    remove_value = st.multiselect("Status value(s) that mean REMOVE", _vals,
                                  default=[v for v in _vals if "remove" in v.lower()], disabled=not ref_status)

    st.subheader("Exclusion sheets")
    e1, e2, e3, e4 = st.columns(4)
    ex_hdr = e1.number_input("Exclude: header row", 1, 20, 1, key="shc_ex_h")
    ex_col = pick("Exclude: SKU column", se.col_options(ex_ws, int(ex_hdr)), "A", e2) if ex_ws else None
    sch_hdr = e3.number_input("Exclude-school: header row", 1, 20, 1, key="shc_sch_h")
    sch_col = pick("Exclude-school: parent SKU column", se.col_options(sch_ws, int(sch_hdr)), "A", e4) if sch_ws else None

    camp_ws = camp_raw = camp_sheet = None
    if camp_file:
        st.subheader("Campaign file")
        camp_raw = camp_file.getvalue()
        camp_wb = load(camp_raw, True)
        cvis = [s for s in camp_wb.sheetnames if camp_wb[s].sheet_state == "visible"]
        k0, k1, k2, k3, k4 = st.columns(5)
        camp_sheet = k0.selectbox("Campaign sheet", cvis, index=0)
        camp_ws = camp_wb[camp_sheet]
        camp_hdr = k1.number_input("Header row", 1, 20, 1, key="shc_camp_h")
        copts = se.col_options(camp_ws, int(camp_hdr))
        camp_vid = pick("Variation ID", copts, "D", k2)
        camp_reco = pick("Recommended Campaign Price", copts, "L", k3)
        camp_price = pick("Campaign Price (to fill)", copts, "K", k4)

    with st.expander("Rules and labels"):
        p1, p2, p3, p4 = st.columns(4)
        parts = p1.number_input("Parent SKU = first N parts of the SKU", 1, 4, 2)
        fill_price = p2.checkbox("Fill Campaign Price with the SRP on eligible rows", True)
        clear_price = p3.checkbox("Clear Campaign Price on the other rows", True)
        l1, l2 = st.columns(2)
        lbl_remove = l1.text_input("Remark: status = remove", "REMOVE")
        lbl_exclude = l2.text_input("Remark: on an exclusion list", "EXCLUDE")

    cfg = se.Config(sc_pid=sc_pid, sc_vid=sc_vid, sc_parent=sc_parent, sc_sku=sc_sku, sc_last_col=last_col,
                    ref_header_row=int(ref_hdr), ref_key=ref_key, ref_status=ref_status, ref_srp=ref_srp,
                    remove_value=tuple(remove_value), ex_header_row=int(ex_hdr), ex_col=ex_col,
                    sch_header_row=int(sch_hdr), sch_col=sch_col, parent_parts=int(parts),
                    fill_price=fill_price, clear_price=clear_price,
                    lbl_remove=lbl_remove.strip() or "REMOVE", lbl_exclude=lbl_exclude.strip() or "EXCLUDE")
    if camp_ws is not None:
        cfg.camp_header_row, cfg.camp_vid, cfg.camp_reco, cfg.camp_price = int(camp_hdr), camp_vid, camp_reco, camp_price

    # ---------------------------------------------------------------- 5. mapping check
    st.header("5. Check the mapping")
    rng = range(int(ref_hdr) + 1, int(ref_hdr) + 6)
    st.caption("First 5 masterfile rows with the selected columns:")
    st.dataframe(pd.DataFrame({"SKU colour": [ref_ws[f"{ref_key}{r}"].value for r in rng],
                               "Status": [ref_ws[f"{ref_status}{r}"].value if ref_status else None for r in rng],
                               "SRP": [ref_ws[f"{ref_srp}{r}"].value for r in rng]}), hide_index=True, width="stretch")
    try:
        d = se.process(comb, ref_ws, ex_ws, sch_ws, cfg)
    except Exception as e:
        st.error(f"Could not process with this mapping: {e}"); st.stop()
    q1, q2, q3, q4 = st.columns(4)
    q1.metric("SC rows", f"{len(d):,}")
    q2.metric("Matched to the masterfile", f"{int(d['found'].sum()):,}")
    q3.metric("On the exclude list", f"{int(d['ex'].sum()):,}")
    q4.metric("On the exclude-school list", f"{int(d['sch'].sum()):,}")
    st.caption(f"Blank SKUs filled from the Parent SKU: {int(d['sku_copied'].sum()):,}.  "
               f"Blank SKUs still empty (no Parent SKU on the row): {int((d['sku'] == '').sum()):,}.")
    if d["found"].mean() < 0.5:
        st.error("Fewer than half of the rows matched – check the SKU reference column / sheet.")
    dup = d[(d["vid"] != "") & d.duplicated("vid", keep=False)]
    if len(dup):
        st.warning(f"{dup['vid'].nunique()} Variation IDs appear more than once in the SC report; the first row is used.")

    # ---------------------------------------------------------------- 6. working file
    st.header("6. Working file (SC report + columns)")
    is_price = d["remarks"].map(lambda x: isinstance(x, (int, float)) and not isinstance(x, bool))
    kinds = {cfg.lbl_remove: (d["remarks"] == cfg.lbl_remove).sum(), cfg.lbl_exclude: (d["remarks"] == cfg.lbl_exclude).sum(),
             "SRP (price)": is_price.sum(), se.NA: (d["remarks"] == se.NA).sum()}
    for col, (k, v) in zip(st.columns(4), kinds.items()):
        col.metric(k, f"{int(v):,}")
    show = ["idx", "vid", "sku", "key", "status", "srp", "ex", "sch", "remarks"]
    t_all, t_rm, t_ex, t_na = st.tabs(["All", cfg.lbl_remove, cfg.lbl_exclude, se.NA])
    for tab, mask in ((t_all, None), (t_rm, d["remarks"] == cfg.lbl_remove), (t_ex, d["remarks"] == cfg.lbl_exclude),
                      (t_na, d["remarks"] == se.NA)):
        with tab:
            st.dataframe((d if mask is None else d[mask]).astype({"remarks": str}), column_order=show, hide_index=True, width="stretch")
    base = (sc_inputs[0][0].rsplit(".", 1)[0]) if len(sc_inputs) == 1 else "SC_REPORT"
    st.download_button("Download working file (combined SC report + columns)", se.build_working_file(comb, d, cfg),
                       file_name=f"{base}_WORKING.xlsx", mime=XLSX)

    # ---------------------------------------------------------------- 7. campaign sheet
    st.header("7. Campaign sheet")
    if camp_ws is None:
        st.info("Upload the campaign file above to map the remarks and check eligibility."); st.stop()
    cres = se.process_campaign(camp_ws, d, cfg)
    if not len(cres):
        st.error("No Variation IDs were found in the campaign sheet – check the Variation ID column / header row."); st.stop()
    n_true = int((cres["eligible"] == True).sum()); n_false = int((cres["eligible"] == False).sum())
    z1, z2, z3, z4, z5 = st.columns(5)
    z1.metric("Campaign rows", f"{len(cres):,}")
    z2.metric("Eligible (SRP ≤ recommended)", f"{n_true:,}")
    z3.metric("Not eligible", f"{n_false:,}")
    z4.metric("Not compared (remove / exclude / #N/A)", f"{len(cres) - n_true - n_false:,}")
    z5.metric("Variation ID not in SC report", f"{int((~cres['in_sc']).sum()):,}")
    ctabs = st.tabs(["All", "Eligible", "Not eligible", "Not compared"])
    for tab, mask in zip(ctabs, (None, cres["eligible"] == True, cres["eligible"] == False, cres["eligible"].isna())):
        with tab:
            st.dataframe((cres if mask is None else cres[mask]).astype({"remarks": str, "eligible": str}), hide_index=True, width="stretch")
    if fill_price:
        st.caption(f"Campaign Price (column {camp_price}) is filled with the SRP on the {n_true:,} eligible rows.")
    cbase = camp_file.name.rsplit(".", 1)[0]
    st.download_button("Download campaign file (remarks + eligible added)", se.write_campaign_file(camp_raw, camp_sheet, cres, cfg),
                       file_name=f"{cbase}_FILLED.xlsx", mime=XLSX)
