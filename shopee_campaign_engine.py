"""DBC Shopee campaign-joining engine (standalone).

Inputs
  SC report      Shopee mass-update export, usually a ZIP of split .xlsx parts -> combined automatically
  Lists workbook masterfile (SKU colour, status, SRP) + EXCLUDE (full SKUs) + EXCLUDE SCHOLL (parent SKUs)
  Campaign file  Shopee nomination sheet (Variation ID, Recommended Campaign Price, Campaign Price ...)

Working file (SC report + columns)   SKU COLOR | STATUS | SRP | EXCLUDE | EXCLUDE SCHOLL | REMARKS
  SKU colour : first 14 chars for 2-letter prefixes (RS-, KS-), else 15; a blank SKU is copied from the Parent SKU
  REMARKS    : REMOVE (status is a 'remove' value) > EXCLUDE (full SKU on EXCLUDE, or parent SKU on EXCLUDE SCHOLL)
               > the SRP itself > #N/A (SKU colour not in masterfile / no SRP)

Campaign sheet   remarks  = working-file REMARKS mapped by Variation ID
                 eligible = remarks is a price and  SRP <= Recommended Campaign Price  (TRUE / FALSE)
                 Campaign Price = SRP on eligible rows (optional)
"""
from __future__ import annotations
import io, re, zipfile, copy
from dataclasses import dataclass, field
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as cl

NA = "#N/A"
WORK_HEADERS = ["SKU COLOR", "STATUS", "SRP", "EXCLUDE", "EXCLUDE SCHOLL", "REMARKS"]
VALID_PANES = {"bottomRight", "topRight", "bottomLeft", "topLeft"}


@dataclass
class Config:
    # SC report columns (letters in the original export)
    sc_pid: str = "A"
    sc_vid: str = "C"
    sc_parent: str = "E"
    sc_sku: str = "F"
    sc_last_col: str = "O"                 # last ORIGINAL column ('Fail Reason'); anything to the right is ignored
    # masterfile
    ref_header_row: int = 1
    ref_key: str = "A"
    ref_status: str | None = "R"
    ref_srp: str = "T"
    remove_value: tuple = ("remove", "tiktok ok, shopee remove")
    # exclusion lists
    ex_header_row: int = 1
    ex_col: str | None = "A"
    sch_header_row: int = 1
    sch_col: str | None = "A"
    parent_parts: int = 2
    # campaign sheet
    camp_header_row: int = 1
    camp_vid: str = "D"
    camp_reco: str = "L"
    camp_price: str = "K"
    fill_price: bool = True
    clear_price: bool = True
    lbl_remove: str = "REMOVE"
    lbl_exclude: str = "EXCLUDE"


# ------------------------------------------------------------ helpers
def _txt(v):
    return "" if v is None else str(v).strip()


def sku_color(sku) -> str:
    sku = _txt(sku)
    return sku[:14] if len(sku) > 2 and sku[2] == "-" else sku[:15]


def parent_sku(sku, parts=2) -> str:
    return "-".join(_txt(sku).split("-")[:parts])


def _num(v):
    try:
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return np.nan


def _tidy(x):
    return int(x) if float(x).is_integer() else round(float(x), 2)


def _is_id(v) -> bool:
    s = _txt(v)
    return s.isdigit() and len(s) >= 6


def col_options(ws, header_row=1, max_cols=60) -> dict:
    out = {}
    for c in range(1, min(ws.max_column, max_cols) + 1):
        h = ws.cell(header_row, c).value
        txt = "" if h is None else str(h).replace("\n", " ")[:45]
        out[f"{cl(c)} - {txt}" if txt else cl(c)] = cl(c)
    return out


def status_values(ws, header_row, col) -> list:
    if not col:
        return []
    vals = {_txt(ws.cell(r, ci(col)).value) for r in range(header_row + 1, ws.max_row + 1) if ws.cell(r, ci(col)).value not in (None, "")}
    return sorted(v for v in vals if v.upper() not in ("#N/A", "N/A", "NA"))


def _col_set(ws, header_row, col) -> set:
    if not ws or not col:
        return set()
    return {_txt(ws.cell(r, ci(col)).value).upper() for r in range(header_row + 1, ws.max_row + 1) if ws.cell(r, ci(col)).value not in (None, "")}


# ------------------------------------------------------------ combining the SC report parts
def _patch_xlsx(raw: bytes) -> bytes:
    """Shopee exports sometimes carry an invalid pane name (activePane="...") that makes openpyxl refuse the file.
    Drop any pane attribute that is not one of the four valid values."""
    zin = zipfile.ZipFile(io.BytesIO(raw))
    out = io.BytesIO()
    pat = re.compile(r'\s(activePane|pane)="([^"]*)"')
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/") and item.filename.endswith(".xml"):
                txt = data.decode("utf-8", errors="ignore")
                txt = pat.sub(lambda m: m.group(0) if m.group(2) in VALID_PANES else "", txt)
                data = txt.encode("utf-8")
            zout.writestr(item, data)
    return out.getvalue()


def _read_grid(raw: bytes, last: int) -> list:
    """First sheet as a list of rows (values), A..last. Read-only loading is lazy, so a bad pane only fails while
    iterating: on any error the file is patched and read again."""
    def read(data):
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        return [list(r)[:last] + [None] * max(0, last - len(r)) for r in ws.iter_rows(values_only=True)]
    try:
        return read(raw)
    except Exception:
        return read(_patch_xlsx(raw))


def expand_uploads(files) -> list:
    """[(name, bytes)] -> flat list of (name, xlsx bytes): ZIPs are opened, __MACOSX / temp files skipped, natural order."""
    items = []
    for name, raw in files:
        if name.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(raw)) as z:
                for m in z.namelist():
                    base = m.split("/")[-1]
                    if m.lower().endswith(".xlsx") and not base.startswith(("~$", ".")) and "__MACOSX" not in m:
                        items.append((m, z.read(m)))
        elif name.lower().endswith(".xlsx"):
            items.append((name, raw))
    key = lambda t: [int(x) if x.isdigit() else x.lower() for x in re.split(r"(\d+)", t[0])]
    return sorted(items, key=key)


@dataclass
class Combined:
    header_rows: list                      # rows 1..display row (values, A..last col)
    display_row: int                       # 1-based row holding 'Product ID', 'Product Name' ...
    rows: list                             # data rows (values)
    notes: list = field(default_factory=list)


def combine_sc(files, cfg: Config) -> Combined:
    last = ci(cfg.sc_last_col)
    header_rows, display_row, rows, notes = None, None, [], []
    for name, raw in expand_uploads(files):
        try:
            grid = _read_grid(raw, last)
        except Exception as e:
            notes.append(dict(file=name, rows=0, status=f"could not be read ({type(e).__name__})")); continue
        pid = ci(cfg.sc_pid) - 1
        disp = next((i for i, r in enumerate(grid[:15]) if _txt(r[pid]) == "Product ID"), None)
        first = next((i for i, r in enumerate(grid[:30]) if _is_id(r[pid])), None)
        data = [r for r in grid[(first or 0):] if any(v not in (None, "") for v in r)] if first is not None else []
        if disp is None or first is None or not data:
            notes.append(dict(file=name, rows=0, status="skipped - no data rows (empty template)")); continue
        if header_rows is None:
            header_rows, display_row = [r for r in grid[:disp + 1]], disp + 1
        elif [_txt(v) for v in grid[disp]] != [_txt(v) for v in header_rows[-1]]:
            notes.append(dict(file=name, rows=len(data), status="combined - WARNING: header differs from the first file"))
            rows += data; continue
        rows += data
        notes.append(dict(file=name, rows=len(data), status="combined"))
    if header_rows is None:
        raise ValueError("No Shopee SC report with data rows was found in the upload.")
    return Combined(header_rows, display_row, rows, notes)


# ------------------------------------------------------------ analysis of the combined SC report
def process(comb: Combined, ref_ws, ex_ws, sch_ws, cfg: Config) -> pd.DataFrame:
    vid_i, par_i, sku_i = ci(cfg.sc_vid) - 1, ci(cfg.sc_parent) - 1, ci(cfg.sc_sku) - 1
    recs = []
    for k, r in enumerate(comb.rows):
        sku, par = _txt(r[sku_i]), _txt(r[par_i])
        recs.append(dict(idx=k, vid=_txt(r[vid_i]), sku_raw=sku, parent=par, sku=sku or par, sku_copied=(not sku and bool(par))))
    d = pd.DataFrame(recs)
    d["key"] = d["sku"].map(lambda s: sku_color(s) if s else None)
    d["parent_sku"] = d["sku"].map(lambda s: parent_sku(s, cfg.parent_parts) if s else "")

    ref = {}
    for r in range(cfg.ref_header_row + 1, ref_ws.max_row + 1):
        k = ref_ws.cell(r, ci(cfg.ref_key)).value
        if k in (None, ""):
            continue
        k = _txt(k)
        if k in ref:
            continue
        st = ref_ws.cell(r, ci(cfg.ref_status)).value if cfg.ref_status else None
        ref[k] = dict(srp=_num(ref_ws.cell(r, ci(cfg.ref_srp)).value), status=_txt(st) or None)
    rdf = pd.DataFrame.from_dict(ref, orient="index") if ref else pd.DataFrame(columns=["srp", "status"])
    d["found"] = d["key"].notna() & d["key"].isin(rdf.index)
    d["srp"] = d["key"].map(rdf["srp"]) if len(rdf) else np.nan
    d["status"] = d["key"].map(rdf["status"]) if len(rdf) else None
    d.loc[~d["found"], ["srp", "status"]] = np.nan

    ex, sch = _col_set(ex_ws, cfg.ex_header_row, cfg.ex_col), _col_set(sch_ws, cfg.sch_header_row, cfg.sch_col)
    d["ex"] = d["sku"].str.upper().isin(ex)
    d["sch"] = d["parent_sku"].str.upper().isin(sch)
    rm = {str(x).strip().lower() for x in cfg.remove_value}
    out = []
    for r in d.itertuples():
        if pd.notna(r.status) and str(r.status).strip().lower() in rm:  out.append(cfg.lbl_remove)
        elif r.ex or r.sch:                                             out.append(cfg.lbl_exclude)
        elif not r.found or np.isnan(r.srp):                            out.append(NA)
        else:                                                           out.append(_tidy(r.srp))
    d["remarks"] = out
    return d


def build_working_file(comb: Combined, d: pd.DataFrame, cfg: Config, sheet="Sheet1") -> bytes:
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet
    last = ci(cfg.sc_last_col)
    for r in comb.header_rows:
        ws.append(list(r))
    hdr_row = comb.display_row
    for i, h in enumerate(WORK_HEADERS):
        c = ws.cell(hdr_row, last + 1 + i, h)
    for c in range(1, last + 1 + len(WORK_HEADERS)):
        ws.cell(hdr_row, c).font = openpyxl.styles.Font(bold=True)
    sku_c, S = ci(cfg.sc_sku), cfg.sc_sku
    L = {k: cl(last + 1 + i) for i, k in enumerate(["color", "status", "srp", "ex", "sch", "rem"])}
    for x in d.itertuples():
        n = hdr_row + 1 + x.idx
        row = list(comb.rows[x.idx]); row = (row + [None] * last)[:last]
        if x.sku_copied:
            row[sku_c - 1] = x.sku                              # blank SKU <- Parent SKU
        ws.append(row)
        def put(k, v):
            c = ws[f"{L[k]}{n}"]; c.value = v
            if v == NA:
                c.data_type = "s"
        put("color", f'=IF(MID({S}{n},3,1)="-",LEFT({S}{n},14),LEFT({S}{n},15))')
        put("status", x.status if isinstance(x.status, str) else NA)
        put("srp", NA if np.isnan(x.srp) else _tidy(x.srp))
        put("ex", x.sku if x.ex else NA)
        put("sch", x.key if x.sch else NA)
        put("rem", x.remarks)
    ws.freeze_panes = f"A{hdr_row + 1}"
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


# ------------------------------------------------------------ campaign sheet
def first_free_col(ws, header_row) -> int:
    return max((c.column for c in ws[header_row] if c.value not in (None, "")), default=0) + 1


def campaign_rows(ws, cfg: Config) -> list:
    """Data rows of the nomination sheet: rows whose Variation ID looks like an ID (skips Optional/Mandatory + description rows)."""
    return [r for r in range(cfg.camp_header_row + 1, ws.max_row + 1) if _is_id(ws.cell(r, ci(cfg.camp_vid)).value)]


def process_campaign(camp_ws, d: pd.DataFrame, cfg: Config) -> pd.DataFrame:
    m = d.drop_duplicates("vid").set_index("vid")["remarks"]
    recs = []
    for r in campaign_rows(camp_ws, cfg):
        vid = _txt(camp_ws.cell(r, ci(cfg.camp_vid)).value)
        rem = m.get(vid, NA)
        reco = _num(camp_ws.cell(r, ci(cfg.camp_reco)).value)
        is_price = isinstance(rem, (int, float)) and not isinstance(rem, bool)
        elig = (round(float(rem), 2) <= round(reco, 2)) if (is_price and not np.isnan(reco)) else None
        recs.append(dict(row=r, vid=vid, in_sc=vid in m.index, remarks=rem, reco=reco, eligible=elig))
    return pd.DataFrame(recs)


def write_campaign_file(raw: bytes, sheet: str, c: pd.DataFrame, cfg: Config) -> bytes:
    wb = openpyxl.load_workbook(io.BytesIO(raw))
    ws = wb[sheet]
    base = first_free_col(ws, cfg.camp_header_row)
    rem_col, elig_col = cl(base), cl(base + 1)
    for col, h in ((rem_col, "remarks"), (elig_col, "eligible")):
        ws[f"{col}{cfg.camp_header_row}"] = h
        src = ws.cell(cfg.camp_header_row, base - 1)
        if src.has_style:
            t = ws[f"{col}{cfg.camp_header_row}"]
            t.font, t.fill, t.border, t.alignment = copy.copy(src.font), copy.copy(src.fill), copy.copy(src.border), copy.copy(src.alignment)
    for x in c.itertuples():
        n = x.row
        cell = ws[f"{rem_col}{n}"]; cell.value = x.remarks
        if x.remarks == NA:
            cell.data_type = "s"
        if x.eligible is not None:
            ws[f"{elig_col}{n}"] = f"=ROUND({rem_col}{n},2)<=ROUND({cfg.camp_reco}{n},2)"
        if cfg.fill_price:
            p = ws[f"{cfg.camp_price}{n}"]
            if x.eligible:
                p.value = _tidy(x.remarks)
            elif cfg.clear_price:
                p.value = None
    for col, w in ((rem_col, 12), (elig_col, 10)):
        ws.column_dimensions[col].width = w
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()
