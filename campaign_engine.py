"""DBC Lazada campaign-joining engine (standalone - no dependency on the price-update app).

Campaign sheet : Seller SKU, Campaign Price (to fill), Recommended Price (text such as '0 < Price <= 148.25').
Masterfile     : SKU colour (key), Lazada status, SRP (price column chosen by the user).
Exclude sheet  : full SKU codes.     Exclude school sheet : parent SKUs.

Added columns (first free columns after the campaign sheet's own):
  SKU COLOR | status | SRP | Exclude | Exclude Scholl | Eligible | Remarks

REMARKS (first match wins)
  REMOVE   status is one of the 'remove' values
  EXCLUDE  full SKU is on the Exclude sheet, or its parent SKU is on the Exclude-school sheet
  JOIN     Eligible = TRUE   (SRP <= the upper limit of the Recommended Price)
  RDH      Eligible = FALSE
  #N/A     SKU colour not in the masterfile / no SRP
Campaign Price (col G) = SRP for JOIN rows only.
"""
from __future__ import annotations
import io, re, copy, datetime as dt
from dataclasses import dataclass, field
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as cl

NA = "#N/A"
NEW_HEADERS = ["SKU COLOR", "status", "SRP", "Exclude", "Exclude Scholl", "Eligible", "Remarks"]


@dataclass
class Config:
    # campaign sheet
    sc_header_row: int = 1
    sc_sku: str = "A"
    sc_camp: str = "G"
    sc_reco: str = "J"
    # masterfile
    ref_header_row: int = 1
    ref_key: str = "A"
    ref_status: str | None = "AE"
    ref_srp: str = "P"
    remove_value: tuple = ("remove",)
    # exclusion lists (None = not used)
    ex_header_row: int = 1
    ex_col: str | None = "A"
    sch_header_row: int = 1
    sch_col: str | None = "A"
    parent_parts: int = 2                     # S27-38173-BZ065-05 -> S27-38173
    # labels
    lbl_remove: str = "REMOVE"
    lbl_exclude: str = "EXCLUDE"
    lbl_join: str = "JOIN"
    lbl_rdh: str = "RDH"
    clear_other_prices: bool = True
    out_start: str | None = None              # None = first free column

    def labels(self):
        return [self.lbl_join, self.lbl_rdh, self.lbl_exclude, self.lbl_remove, NA]


# ------------------------------------------------------------ helpers
def sku_color(sku) -> str:
    sku = str(sku or "").strip()
    return sku[:14] if len(sku) > 2 and sku[2] == "-" else sku[:15]


def parent_sku(sku, parts=2) -> str:
    return "-".join(str(sku or "").strip().split("-")[:parts])


def _num(v):
    try:
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return np.nan


_UPPER = re.compile(r"<=\s*([0-9][0-9,]*\.?[0-9]*)")


def reco_upper(v) -> float:
    """Upper limit of the Recommended Price: '0 < Price <= 148.25' -> 148.25; a plain number is used as is."""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v or "").strip()
    m = _UPPER.search(s)
    if m:
        return float(m.group(1).replace(",", ""))
    return _num(s)


def col_options(ws, header_row=1, max_cols=60) -> dict:
    out = {}
    for c in range(1, min(ws.max_column, max_cols) + 1):
        h = ws.cell(header_row, c).value
        if isinstance(h, (dt.datetime, dt.date)):
            txt = h.strftime("%d %b %Y") + ("  (check year)" if h.year < 2020 else "")
        else:
            txt = "" if h is None else str(h).replace("\n", " ")[:45]
        out[f"{cl(c)} - {txt}" if txt else cl(c)] = cl(c)
    return out


def status_values(ws, header_row, col) -> list:
    if not col:
        return []
    vals = {str(ws.cell(r, ci(col)).value).strip() for r in range(header_row + 1, ws.max_row + 1)
            if ws.cell(r, ci(col)).value not in (None, "")}
    return sorted(v for v in vals if v.upper() not in ("#N/A", "N/A", "NA"))


def _col_set(ws, header_row, col) -> set:
    if not ws or not col:
        return set()
    return {str(ws.cell(r, ci(col)).value).strip().upper() for r in range(header_row + 1, ws.max_row + 1)
            if ws.cell(r, ci(col)).value not in (None, "")}


# ------------------------------------------------------------ processing
def process(sc_ws, ref_ws, ex_ws, sch_ws, cfg: Config) -> pd.DataFrame:
    g = lambda r, c: sc_ws.cell(r, ci(c)).value
    rows = [r for r in range(cfg.sc_header_row + 1, sc_ws.max_row + 1) if g(r, cfg.sc_sku) not in (None, "")]
    d = pd.DataFrame([dict(row=r, sku=str(g(r, cfg.sc_sku)).strip(), reco=g(r, cfg.sc_reco)) for r in rows])
    d["key"] = d["sku"].map(sku_color)
    d["parent"] = d["sku"].map(lambda s: parent_sku(s, cfg.parent_parts))
    d["upper"] = d["reco"].map(reco_upper)

    recs = {}
    for r in range(cfg.ref_header_row + 1, ref_ws.max_row + 1):
        k = ref_ws.cell(r, ci(cfg.ref_key)).value
        if k in (None, ""):
            continue
        k = str(k).strip()
        if k in recs:                                          # first hit wins, like MATCH(..,0)
            continue
        st = ref_ws.cell(r, ci(cfg.ref_status)).value if cfg.ref_status else None
        recs[k] = dict(srp=_num(ref_ws.cell(r, ci(cfg.ref_srp)).value),
                       status=None if st in (None, "") else str(st).strip())
    ref = pd.DataFrame.from_dict(recs, orient="index") if recs else pd.DataFrame(columns=["srp", "status"])
    d["found"] = d["key"].isin(ref.index)
    d["srp"] = d["key"].map(ref["srp"]) if len(ref) else np.nan
    d["status"] = d["key"].map(ref["status"]) if len(ref) else None
    d.loc[~d["found"], ["srp", "status"]] = np.nan

    ex = _col_set(ex_ws, cfg.ex_header_row, cfg.ex_col)
    sch = _col_set(sch_ws, cfg.sch_header_row, cfg.sch_col)
    d["ex"] = d["sku"].str.upper().isin(ex)
    d["sch"] = d["parent"].str.upper().isin(sch)
    d["eligible"] = np.where(d["srp"].notna() & d["upper"].notna(), d["srp"] <= d["upper"] + 1e-9, np.nan)

    rm = {str(x).strip().lower() for x in cfg.remove_value}
    out = []
    for r in d.itertuples():
        if pd.notna(r.status) and str(r.status).strip().lower() in rm:   out.append(cfg.lbl_remove)
        elif r.ex or r.sch:                                              out.append(cfg.lbl_exclude)
        elif pd.isna(r.eligible):                                        out.append(NA)
        else:                                                            out.append(cfg.lbl_join if r.eligible == 1 else cfg.lbl_rdh)
    d["remarks"] = out
    return d


# ------------------------------------------------------------ outputs
def _tidy(x):
    return int(x) if float(x).is_integer() else round(float(x), 2)


def _fill_campaign_price(ws, d, cfg: Config):
    for x in d.itertuples():
        c = ws[f"{cfg.sc_camp}{x.row}"]
        if x.remarks == cfg.lbl_join:
            c.value = _tidy(x.srp)
        elif cfg.clear_other_prices:
            c.value = None


def write_working_file(wb, sc_sheet: str, d: pd.DataFrame, cfg: Config) -> bytes:
    """Whole workbook (all sheets kept) + analysis columns + Campaign Price filled for JOIN rows."""
    ws = wb[sc_sheet]
    base = ci(cfg.out_start) if cfg.out_start else ws.max_column + 1
    L = {k: cl(base + i) for i, k in enumerate(["color", "status", "srp", "ex", "sch", "elig", "rem"])}
    hdr = ws.cell(cfg.sc_header_row, max(base - 1, 1))
    for i, h in enumerate(NEW_HEADERS):
        c = ws.cell(cfg.sc_header_row, base + i, h)
        if hdr.has_style:
            c.font, c.fill, c.border, c.alignment = (copy.copy(hdr.font), copy.copy(hdr.fill), copy.copy(hdr.border), copy.copy(hdr.alignment))

    def put(n, k, v):
        c = ws[f"{L[k]}{n}"]; c.value = v
        if v == NA:
            c.data_type = "s"

    S, J = cfg.sc_sku, cfg.sc_reco
    rm_or = ",".join(f'{L["status"]}{{n}}="{str(v).strip()}"' for v in cfg.remove_value) or "FALSE"
    for x in d.itertuples():
        n = x.row
        put(n, "color", f'=IF(MID({S}{n},3,1)="-",LEFT({S}{n},14),LEFT({S}{n},15))')
        put(n, "status", x.status if isinstance(x.status, str) else NA)
        put(n, "srp", NA if np.isnan(x.srp) else _tidy(x.srp))
        put(n, "ex", x.sku if x.ex else NA)
        put(n, "sch", x.parent if x.sch else NA)
        put(n, "elig", f'=IFERROR(IF(ISNUMBER({L["srp"]}{n}),{L["srp"]}{n}<=IF(ISNUMBER({J}{n}),{J}{n},'
                       f'VALUE(TRIM(MID({J}{n},FIND("<=",{J}{n})+2,20)))),"{NA}"),"{NA}")')
        put(n, "rem", f'=IF(OR({rm_or.format(n=n)}),"{cfg.lbl_remove}",IF(OR({L["ex"]}{n}<>"{NA}",{L["sch"]}{n}<>"{NA}"),'
                      f'"{cfg.lbl_exclude}",IF({L["elig"]}{n}=TRUE,"{cfg.lbl_join}",IF({L["elig"]}{n}=FALSE,"{cfg.lbl_rdh}","{NA}"))))')
    for col, w in zip(L.values(), [18, 10, 9, 20, 14, 10, 11]):
        ws.column_dimensions[col].width = w
    _fill_campaign_price(ws, d, cfg)
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


def upload_file(raw: bytes, sc_sheet: str, d: pd.DataFrame, cfg: Config, only_join=False) -> bytes:
    """Clean file: only the campaign sheet, original columns, Campaign Price filled. With only_join the sheet keeps the
    header plus JOIN rows (values only)."""
    wb = openpyxl.load_workbook(io.BytesIO(raw))
    for name in list(wb.sheetnames):
        if name != sc_sheet:
            del wb[name]
    ws = wb[sc_sheet]
    _fill_campaign_price(ws, d, cfg)
    if only_join:
        keep = set(d.loc[d["remarks"] == cfg.lbl_join, "row"])
        ncol = ws.max_column
        out = openpyxl.Workbook(); o = out.active; o.title = sc_sheet
        for r in range(1, cfg.sc_header_row + 1):
            for c in range(1, ncol + 1):
                s, t = ws.cell(r, c), o.cell(r, c, ws.cell(r, c).value)
                if s.has_style:
                    t.font, t.fill, t.border, t.alignment = copy.copy(s.font), copy.copy(s.fill), copy.copy(s.border), copy.copy(s.alignment)
        k = cfg.sc_header_row
        for r in range(cfg.sc_header_row + 1, ws.max_row + 1):
            if r in keep:
                k += 1
                for c in range(1, ncol + 1):
                    o.cell(k, c, ws.cell(r, c).value)
        for key, dim in ws.column_dimensions.items():
            if dim.width:
                o.column_dimensions[key].width = dim.width
        wb = out
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()
