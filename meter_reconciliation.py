#!/usr/bin/env python3
"""
Daily Meter Reconciliation - Stock vs Transact, Maplogiq and HES
================================================================

Automates the daily check:
  1. Every meter on the Stock list must be on Transact, Maplogiq and HES.
  2. The Stock "Assigned IP" must match the IP on HES.
  3. Meters captured on Maplogiq must be on Transact and on HES (and in Stock).
  4. Meter quantities per system are compared against the Stock list.

A meter counts as "captured on Maplogiq" when it appears in EITHER
  - "Smart Meter Number", or
  - "Meter Number for Meter Already Replaced" (used when the task could not be
    completed because a smart meter was already installed).
    Only valid 11-digit numbers starting with 04 are taken from this column.

For every captured meter the report also carries:
  - Maplogiq Status and Approved date (job card approval date) - shown on
    Stock_Exceptions for exception meters that are on Maplogiq.
    "0000-00-00 00:00:00" (not yet approved) is shown as blank.
  - GPS Lat / GPS Lon (where the job card was completed) - shown on
    Maplogiq_Check. Maplogiq exports two GPS blocks: one after
    "Meter Number for Meter Already Replaced" and one after "Photo Of Smart Meter
    & Number". Meters captured via Smart Meter Number use the second block;
    meters captured via Meter Already Replaced use the first block.

It reads the raw data only (it does NOT depend on the lookup formulas in the
Stock sheet) and writes a finished report workbook with three sheets:
  Summary, Stock_Exceptions, Maplogiq_Check

Usage
-----
  python meter_reconciliation.py "Transact vs HES ve Maplogiq vs Stock_11 Dec 2026.xlsx"
  python meter_reconciliation.py daily.xlsx --out "Reconciliation_11 Dec 2026.xlsx"
  python meter_reconciliation.py daily.xlsx --transact transact.csv --hes hes_export.xlsx

Requires: Python 3.9+, pandas, openpyxl (pip install pandas openpyxl)

Column names expected (same as the current daily workbook)
----------------------------------------------------------
  Stock: header row containing "Meters" and "Assigned IP" (found automatically)
  Transact: "STSMeter No"
  Maplogiq: "Smart Meter Number", "Registered By",
            "Meter Number for Meter Already Replaced", "Status", "Approved",
            and the GPS Lat / GPS Lon columns (Status, Approved and GPS are
            optional - the report leaves them blank with a warning if missing)
  HES: "Meter Number", "Meter State", "Last Profile Received",
       "Meter IPAddress", "Date Added"
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------- #
# Configuration - change here if a column name or sheet name changes
# --------------------------------------------------------------------------- #
SHEETS = {"stock": "Stock", "transact": "Transact", "maplogiq": "Maplogiq", "hes": "HES"}

STOCK_METER_HDR = "Meters"
STOCK_IP_HDR = "Assigned IP"
TRANSACT_METER = "STSMeter No"
MAPLOGIQ_METER = "Smart Meter Number"
MAPLOGIQ_REPLACED = "Meter Number for Meter Already Replaced"
MAPLOGIQ_USER = "Registered By"
MAPLOGIQ_STATUS = "Status"
MAPLOGIQ_APPROVED = "Approved"
GPS_LAT_PREFIX = "GPS Lat"   # the export has two GPS blocks, located by position
GPS_LON_PREFIX = "GPS Lon"
HES_METER = "Meter Number"
HES_STATE = "Meter State"
HES_PROFILE = "Last Profile Received"
HES_IP = "Meter IPAddress"
HES_DATE = "Date Added"

SRC_SMART = "Smart Meter Number"
SRC_REPLACED = "Meter Already Replaced"

NO_PROFILE_TEXT = "No Profile Received"
METER_LEN = 11  # meter numbers are 11 digits, leading zero (e.g. 04304151006)

NAVY, LIGHT = "1F3864", "D9E2F3"
FILL_OK, FONT_OK = "C6EFCE", "006100"
FILL_BAD, FONT_BAD = "FFC7CE", "9C0006"
FILL_INFO, FONT_INFO = "EDEDED", "404040"

DATE_FMT = "yyyy-mm-dd hh:mm"
GPS_FMT = "0.000000"


# --------------------------------------------------------------------------- #
# Loading and cleaning
# --------------------------------------------------------------------------- #
def norm_meter(value) -> str:
    """Return a clean 11-digit meter string, or '' if the cell is blank/invalid."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    s = str(value).strip()
    if s.lower() in ("", "nan", "none", "#n/a"):
        return ""
    if re.fullmatch(r"\d+\.0+", s):  # Excel numeric cell exported as 4304151006.0
        s = s.split(".")[0]
    if not s.isdigit():
        return ""
    return s.zfill(METER_LEN)  # restore a leading zero lost by number formatting


def norm_replaced(value) -> str:
    """'Meter Number for Meter Already Replaced' is free text on Maplogiq (it holds
    values such as 0, NO or 10-digit numbers). Accept only a valid 11-digit meter
    number starting with 04 - no zero-padding, so malformed entries are ignored."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    s = str(value).strip()
    return s if re.fullmatch(r"04\d{9}", s) else ""


def clean_text(series: pd.Series) -> pd.Series:
    return series.fillna("").astype(str).str.strip()


def to_number(series: pd.Series) -> pd.Series:
    """Text -> float; blanks and non-numbers become NaN."""
    return pd.to_numeric(series.fillna("").astype(str).str.strip(), errors="coerce")


def to_datetime(series: pd.Series) -> pd.Series:
    """Maplogiq date text -> datetime. '0000-00-00 00:00:00' (not approved) and blanks become NaT."""
    s = series.fillna("").astype(str).str.strip()
    s = s.where(~s.str.startswith("0000"), "")
    return pd.to_datetime(s, errors="coerce")


def read_source(path: Path, sheet: str, header=0) -> pd.DataFrame:
    """Read a sheet from .xlsx/.xlsm or a .csv as text (so meter numbers keep their zeros)."""
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path, dtype=str, header=header, keep_default_na=False)
    return pd.read_excel(path, sheet_name=sheet, dtype=str, header=header,
                         keep_default_na=False, engine="openpyxl")


def need_columns(df: pd.DataFrame, cols, label: str):
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in cols if c not in df.columns]
    if missing:
        sys.exit(f"[{label}] missing column(s): {missing}\n Found: {list(df.columns)[:15]}...")


def load_stock(path: Path, sheet: str) -> pd.DataFrame:
    raw = read_source(path, sheet, header=None)
    # the Stock sheet has summary rows above the real header - find the "Meters" row
    hdr_row = None
    for i in range(min(len(raw), 30)):
        if STOCK_METER_HDR in [str(v).strip() for v in raw.iloc[i].tolist()]:
            hdr_row = i
            break
    if hdr_row is None:
        sys.exit(f"[Stock] could not find a header row containing '{STOCK_METER_HDR}' in the first 30 rows.")
    df = raw.iloc[hdr_row + 1:].copy()
    df.columns = [str(c).strip() for c in raw.iloc[hdr_row].tolist()]
    need_columns(df, [STOCK_METER_HDR, STOCK_IP_HDR], "Stock")
    out = pd.DataFrame({
        "meter": df[STOCK_METER_HDR].map(norm_meter),
        "stock_ip": clean_text(df[STOCK_IP_HDR]),
    })
    return out[out["meter"] != ""].reset_index(drop=True)


def load_transact(path: Path, sheet: str) -> pd.DataFrame:
    df = read_source(path, sheet)
    need_columns(df, [TRANSACT_METER], "Transact")
    return pd.DataFrame({"meter": df[TRANSACT_METER].map(norm_meter)}).query("meter != ''")


def _gps_blocks(df: pd.DataFrame):
    """Locate the two GPS blocks in the Maplogiq export by position.

    The export has the GPS columns twice (the second set is renamed by Excel /
    Power Query to e.g. 'GPS Lat_1', or by pandas to 'GPS Lat.1'), so we go by
    where they sit rather than by exact name:
      - block after 'Meter Number for Meter Already Replaced' -> replaced jobs
      - block after 'Smart Meter Number'                      -> smart meter jobs
    Returns ((lat, lon) for replaced, (lat, lon) for smart); entries are column
    names or None.
    """
    cols = list(df.columns)
    pos_rep = cols.index(MAPLOGIQ_REPLACED) if MAPLOGIQ_REPLACED in cols else -1
    pos_smart = cols.index(MAPLOGIQ_METER)

    def first_after(prefix, start, stop=None):
        for i in range(start + 1, len(cols) if stop is None else stop):
            if cols[i].startswith(prefix):
                return cols[i]
        return None

    rep = (first_after(GPS_LAT_PREFIX, pos_rep, pos_smart),
           first_after(GPS_LON_PREFIX, pos_rep, pos_smart)) if pos_rep >= 0 else (None, None)
    smart = (first_after(GPS_LAT_PREFIX, pos_smart), first_after(GPS_LON_PREFIX, pos_smart))
    return rep, smart


def load_maplogiq(path: Path, sheet: str) -> tuple[pd.DataFrame, int]:
    """Return every meter captured on Maplogiq plus the number of records with no meter.

    Captured = Smart Meter Number, plus any valid number in 'Meter Number for Meter
    Already Replaced' that is not already a Smart Meter Number (listed once each).
    Smart Meter Number rows come first, so they win when a meter is in both.
    Each captured meter also carries its Maplogiq status, approved date and GPS.
    """
    df = read_source(path, sheet)
    need_columns(df, [MAPLOGIQ_METER, MAPLOGIQ_USER], "Maplogiq")
    n = len(df)
    blank = pd.Series([""] * n, index=df.index)

    smart_raw = clean_text(df[MAPLOGIQ_METER])
    user = clean_text(df[MAPLOGIQ_USER])
    smart = df[MAPLOGIQ_METER].map(norm_meter)

    if MAPLOGIQ_REPLACED in df.columns:
        replaced = df[MAPLOGIQ_REPLACED].map(norm_replaced)
    else:
        print(f" WARNING: Maplogiq has no '{MAPLOGIQ_REPLACED}' column - "
              f"only Smart Meter Number is used.")
        replaced = blank

    status = clean_text(df[MAPLOGIQ_STATUS]) if MAPLOGIQ_STATUS in df.columns else blank
    if MAPLOGIQ_STATUS not in df.columns:
        print(f" WARNING: Maplogiq has no '{MAPLOGIQ_STATUS}' column - status left blank.")
    approved = to_datetime(df[MAPLOGIQ_APPROVED]) if MAPLOGIQ_APPROVED in df.columns \
        else pd.Series(pd.NaT, index=df.index)
    if MAPLOGIQ_APPROVED not in df.columns:
        print(f" WARNING: Maplogiq has no '{MAPLOGIQ_APPROVED}' column - approved date left blank.")

    (rep_lat_c, rep_lon_c), (sm_lat_c, sm_lon_c) = _gps_blocks(df)
    nan = pd.Series(float("nan"), index=df.index)
    sm_lat = to_number(df[sm_lat_c]) if sm_lat_c else nan
    sm_lon = to_number(df[sm_lon_c]) if sm_lon_c else nan
    rep_lat = to_number(df[rep_lat_c]) if rep_lat_c else nan
    rep_lon = to_number(df[rep_lon_c]) if rep_lon_c else nan
    if not (sm_lat_c and sm_lon_c):
        print(" WARNING: GPS columns after 'Smart Meter Number' not found - GPS left blank for those meters.")
    if MAPLOGIQ_REPLACED in df.columns and not (rep_lat_c and rep_lon_c):
        print(" WARNING: GPS columns after 'Meter Number for Meter Already Replaced' not found.")

    def rows(meter, source, lat, lon):
        return pd.DataFrame({"meter": meter, "registered_by": user, "captured_as": source,
                             "maplogiq_status": status, "maplogiq_approved": approved,
                             "gps_lat": lat, "gps_lon": lon})

    smart_rows = rows(smart, SRC_SMART, sm_lat, sm_lon)
    smart_rows = smart_rows[smart_rows["meter"] != ""]

    rep_rows = rows(replaced, SRC_REPLACED, rep_lat, rep_lon)
    rep_rows = rep_rows[rep_rows["meter"] != ""]
    rep_rows = rep_rows[~rep_rows["meter"].isin(set(smart_rows["meter"]))]
    rep_rows = rep_rows.drop_duplicates("meter", keep="first")

    captured = pd.concat([smart_rows, rep_rows], ignore_index=True)
    no_meter = int(((smart_raw == "") & (replaced == "")).sum())
    return captured, no_meter


def load_hes(path: Path, sheet: str) -> pd.DataFrame:
    df = read_source(path, sheet)
    need_columns(df, [HES_METER, HES_STATE, HES_PROFILE, HES_IP, HES_DATE], "HES")
    return pd.DataFrame({
        "meter": df[HES_METER].map(norm_meter),
        "hes_state": clean_text(df[HES_STATE]),
        "hes_profile": clean_text(df[HES_PROFILE]),
        "hes_ip": clean_text(df[HES_IP]),
        "hes_date": clean_text(df[HES_DATE]),
    }).query("meter != ''").reset_index(drop=True)


# --------------------------------------------------------------------------- #
# Reconciliation
# --------------------------------------------------------------------------- #
def reconcile(stock, transact, maplogiq, hes, maplogiq_no_meter):
    # first match wins (same behaviour as the VLOOKUP / XLOOKUP in the workbook)
    hes_u = hes.drop_duplicates("meter", keep="first").set_index("meter")
    map_u = maplogiq.drop_duplicates("meter", keep="first").set_index("meter")
    t_set, m_set, h_set = set(transact["meter"]), set(map_u.index), set(hes_u.index)
    s_set = set(stock["meter"])

    s = stock.copy()
    s["on_transact"] = s["meter"].isin(t_set)
    s["on_maplogiq"] = s["meter"].isin(m_set)   # Smart Meter Number OR Meter Already Replaced
    s["on_hes"] = s["meter"].isin(h_set)
    s["username"] = s["meter"].map(map_u["registered_by"]).fillna("")
    s["maplogiq_status"] = s["meter"].map(map_u["maplogiq_status"]).fillna("")
    s["maplogiq_approved"] = pd.to_datetime(s["meter"].map(map_u["maplogiq_approved"]), errors="coerce")
    s["hes_state"] = s["meter"].map(hes_u["hes_state"]).fillna("")
    s["hes_profile"] = s["meter"].map(hes_u["hes_profile"]).fillna("")
    s["hes_ip"] = s["meter"].map(hes_u["hes_ip"]).fillna("")
    s["ip_match"] = s["on_hes"] & (s["stock_ip"] == s["hes_ip"])
    s["n_missing"] = 3 - s[["on_transact", "on_maplogiq", "on_hes"]].sum(axis=1)

    def issue(r):
        parts = []
        if not r.on_transact:
            parts.append("Not on Transact")
        if not r.on_maplogiq:
            parts.append("Not on Maplogiq")
        if not r.on_hes:
            parts.append("Not on HES")
        elif not r.ip_match:
            parts.append("HES IP differs")
        return "; ".join(parts)

    s["issue"] = s.apply(issue, axis=1)
    exceptions = s[s["issue"] != ""].copy()

    m = map_u.reset_index()
    m["on_transact"] = m["meter"].isin(t_set)
    m["on_hes"] = m["meter"].isin(h_set)
    m["in_stock"] = m["meter"].isin(s_set)
    m["hes_state"] = m["meter"].map(hes_u["hes_state"]).fillna("Not on HES")
    m["hes_ip"] = m["meter"].map(hes_u["hes_ip"]).fillna("Not on HES")
    stock_ip = stock.drop_duplicates("meter").set_index("meter")["stock_ip"]
    m["stock_ip"] = m["meter"].map(stock_ip).fillna("Not in Stock")

    def m_result(r):
        parts = []
        if not r.on_transact:
            parts.append("Not on Transact")
        if not r.on_hes:
            parts.append("Not on HES")
        if not r.in_stock:
            parts.append("Not in Stock")
        return "; ".join(parts) or "OK"

    m["result"] = m.apply(m_result, axis=1)
    return s, exceptions, m, dict(transact=t_set, maplogiq=m_set, hes=h_set,
                                  maplogiq_no_meter=maplogiq_no_meter)


def build_summary(s, m, sets, raw_counts):
    """Return (key_findings, sections). Mirrors the Summary sheet in the daily workbook."""
    n = len(s)
    ok = lambda c, e: "Info" if e is None else ("OK" if c == e else "Review")

    n_on = {k: int(s[f"on_{k}"].sum()) for k in ("transact", "maplogiq", "hes")}
    all3 = int(((s.n_missing) == 0).sum())
    on_hes = n_on["hes"]
    ip_ok = int(s["ip_match"].sum())
    ip_diff = on_hes - ip_ok
    online = int(((s.on_hes) & (s.hes_state.str.upper() == "ONLINE")).sum())
    offline = int(((s.on_hes) & (s.hes_state.str.upper() == "OFFLINE")).sum())
    no_prof = int(((s.on_hes) & (s.hes_profile == NO_PROFILE_TEXT)).sum())

    mt = len(m)
    m_t = int(m.on_transact.sum())
    m_h = int(m.on_hes.sum())
    m_s = int(m.in_stock.sum())
    m_ok = int((m.result == "OK").sum())
    m_rep = int((m.captured_as == SRC_REPLACED).sum())

    sec1 = [  # system, in system, stock found, stock missing
        ("Stock list (all meters)", n, None, None),
        ("Transact", raw_counts["transact"], n_on["transact"], n - n_on["transact"]),
        ("Maplogiq", raw_counts["maplogiq"], n_on["maplogiq"], n - n_on["maplogiq"]),
        ("HES", raw_counts["hes"], n_on["hes"], n - n_on["hes"]),
    ]

    def row(check, count, base, expected, note=""):
        pct = (count / base) if base else None
        return (check, count, pct, expected, ok(count, expected), note)

    sec2 = [
        row("Stock meters on Transact, Maplogiq and HES", all3, n, n, "Expected = every Stock meter"),
        row("Missing from at least one system", n - all3, n, 0, "Needs follow-up - see Stock_Exceptions"),
        row("Missing from Transact", n - n_on["transact"], n, 0),
        row("Missing from Maplogiq", n - n_on["maplogiq"], n, 0),
        row("Missing from HES", n - n_on["hes"], n, 0),
        row("Missing from exactly 1 system", int((s.n_missing == 1).sum()), n, 0),
        row("Missing from exactly 2 systems", int((s.n_missing == 2).sum()), n, 0),
        row("Missing from all 3 systems", int((s.n_missing == 3).sum()), n, 0, "Not yet loaded on any system"),
    ]
    sec3 = [
        row("Stock meters found on HES", on_hes, n, n),
        row("HES IP matches the Stock assigned IP", ip_ok, n, on_hes, "Expected = every Stock meter that is on HES"),
        row("On HES but IP differs from Stock", ip_diff, n, 0, 'Listed on Stock_Exceptions as "HES IP differs"'),
        row("On HES - ONLINE", online, n, None, "Meter state on HES"),
        row("On HES - OFFLINE", offline, n, None, "Meter state on HES"),
        row("On HES - no profile received", no_prof, n, None, "Never reported a profile"),
    ]
    sec4 = [
        row("Meters captured on Maplogiq", mt, mt, mt,
            "Maplogiq meters - Smart Meter Number plus Meter Number for Meter Already Replaced"),
        row("Captured on Transact", m_t, mt, mt),
        row("Not on Transact", mt - m_t, mt, 0, "Captured on Maplogiq but not on Transact"),
        row("On HES", m_h, mt, mt),
        row("Not on HES", mt - m_h, mt, 0, "Captured on Maplogiq but not on HES"),
        row("In the Stock list", m_s, mt, mt),
        row("Not in the Stock list", mt - m_s, mt, 0, "Captured on Maplogiq but missing from Stock"),
        row("Fully reconciled (Transact, HES and Stock)", m_ok, mt, mt, "See Maplogiq_Check for the meter-by-meter result"),
        ("Maplogiq records with no meter number captured", sets["maplogiq_no_meter"], None, None, "Info",
         "Neither a Smart Meter Number nor a valid Meter Already Replaced number - information only"),
        row('Captured via "Meter Number for Meter Already Replaced"', m_rep, mt, None,
            "Smart meter already installed - captured under Meter Already Replaced, not Smart Meter Number"),
    ]

    f = lambda x: f"{x:,}"
    key = [
        f"{f(all3)} of {f(n)} Stock meters ({all3 / n:.1%}) are on Transact, Maplogiq and HES; "
        f"{f(n - all3)} are missing from at least one system.",
        f"Stock meters found - Transact {f(n_on['transact'])}, Maplogiq {f(n_on['maplogiq'])}, HES {f(n_on['hes'])}.",
        f"HES: {f(ip_ok)} of {f(on_hes)} Stock meters on HES carry the Stock assigned IP; {f(ip_diff)} have a "
        f"different IP. {f(online)} online, {f(offline)} offline.",
        f"Maplogiq: {f(mt)} meters captured (incl. {f(m_rep)} via Meter Already Replaced) - {f(mt - m_t)} not on "
        f"Transact, {f(mt - m_h)} not on HES, {f(mt - m_s)} not in Stock.",
    ]
    sections = [
        ("1 Meter quantities by system", "q", sec1),
        ("2 Stock list vs the three systems", "% of Stock", sec2),
        ("3 HES check - IP address and meter state", "% of Stock", sec3),
        ("4 Maplogiq meters vs Transact and HES", "% of Maplogiq", sec4),
    ]
    return key, sections


# --------------------------------------------------------------------------- #
# Report writing
# --------------------------------------------------------------------------- #
THIN = Side(style="thin", color="D9D9D9")


def _fill(hex_):
    return PatternFill("solid", start_color=hex_, end_color=hex_)


def _status_style(cell):
    v = cell.value
    fill, font = {"OK": (FILL_OK, FONT_OK), "Review": (FILL_BAD, FONT_BAD),
                  "Info": (FILL_INFO, FONT_INFO)}.get(v, (None, None))
    if fill:
        cell.fill = _fill(fill)
        cell.font = Font(bold=True, color=font, size=10.5)
    cell.alignment = Alignment(horizontal="center")


def write_summary(ws, report_date, key, sections):
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFG", (2, 46, 17, 17, 17, 12, 58)):
        ws.column_dimensions[col].width = w

    ws["B1"] = "Daily Meter Reconciliation Summary"
    ws["B1"].font = Font(size=20, bold=True, color=NAVY)
    ws.row_dimensions[1].height = 30
    ws["B2"] = f"Stock list vs Transact, Maplogiq and HES | HES data as at {report_date}"
    ws["B2"].font = Font(italic=True, color="595959")

    def band(r, text):
        for c in "BCDEFG":
            ws[f"{c}{r}"].fill = _fill(NAVY)
        ws[f"B{r}"] = text
        ws[f"B{r}"].font = Font(bold=True, color="FFFFFF", size=12)
        ws.row_dimensions[r].height = 22

    def header(r, labels):
        for c, lab in zip("BCDEFG", labels):
            cell = ws[f"{c}{r}"]
            cell.value = lab
            cell.fill = _fill(LIGHT)
            cell.font = Font(bold=True, color=NAVY)
            cell.alignment = Alignment(horizontal="left" if c in "BG" else "center",
                                       vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 32

    r = 4
    band(r, "Key findings")
    for line in key:
        r += 1
        ws[f"B{r}"] = "\u2022 " + line
        ws[f"B{r}"].font = Font(size=11, color="262626")
        ws.row_dimensions[r].height = 20
    r += 2

    for title, kind, rows in sections:
        band(r, title)
        r += 1
        if kind == "q":
            header(r, ["System", "Meters in system", "Stock meters found", "Stock meters missing", "Status", "Note"])
        else:
            header(r, ["Check", "Meters", kind, "Expected", "Status", "Note"])
        r += 1
        for rec in rows:
            if kind == "q":
                name, total, found, missing = rec
                status = "" if missing is None else ("OK" if missing == 0 else "Review")
                if found is None:
                    note = "Meters on the Stock sheet - the reference list"
                elif name == "Maplogiq":
                    note = "Stock meters not found in Maplogiq (Smart Meter Number or Meter Number for Meter Already Replaced)"
                else:
                    note = f"Stock meters not found in {name}"
                vals = [name, total, found, missing, status, note]
                fmts = [None, "#,##0", "#,##0", "#,##0", None, None]
            else:
                check, count, pct, expected, status, note = rec
                vals = [check, count, pct, expected, status, note]
                fmts = [None, "#,##0", "0.0%", "#,##0", None, None]
            for c, v, nf in zip("BCDEFG", vals, fmts):
                cell = ws[f"{c}{r}"]
                cell.value = v
                cell.border = Border(bottom=THIN)
                cell.font = Font(size=10.5, color="595959" if c == "G" else "000000")
                if nf:
                    cell.number_format = nf
                    cell.alignment = Alignment(horizontal="right")
            ws[f"C{r}"].font = Font(size=10.5, bold=(kind == "q" or rec is rows[0]))
            if rec is rows[0]:
                ws[f"B{r}"].font = Font(size=10.5, bold=True)
            _status_style(ws[f"F{r}"])
            r += 1
        r += 1

    band(r, "Notes")
    for line in (
        "Match key: the 11-digit meter number. Transact = STSMeter No, Maplogiq = Smart Meter Number or, when a smart "
        "meter was already installed, Meter Number for Meter Already Replaced, HES = Meter Number.",
        "Generated by meter_reconciliation.py from the raw Stock, Transact, Maplogiq and HES data.",
        "Status: OK = result equals Expected; Review = needs follow-up; Info = for information only.",
    ):
        r += 1
        ws[f"B{r}"] = line
        ws[f"B{r}"].font = Font(italic=True, color="595959")


def write_table(ws, title, subtitle, headers, rows, widths, yes_no_cols=(), ok_col=None, col_formats=None):
    """col_formats: {column number: Excel number format} applied to the data cells."""
    col_formats = col_formats or {}
    ws.sheet_view.showGridLines = False
    ws["A1"] = title
    ws["A1"].font = Font(size=16, bold=True, color=NAVY)
    ws["A2"] = subtitle
    ws["A2"].font = Font(italic=True, color="595959")
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=4, column=i, value=h)
        c.fill, c.font = _fill(NAVY), Font(bold=True, color="FFFFFF")
        c.alignment = Alignment(vertical="center", horizontal="center" if i in yes_no_cols else "left")
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[4].height = 22
    bad_fill, bad_font = _fill(FILL_BAD), Font(color=FONT_BAD)
    for r_i, row in enumerate(rows, start=5):
        for c_i, v in enumerate(row, start=1):
            c = ws.cell(row=r_i, column=c_i, value=v)
            if c_i in col_formats and v is not None:
                c.number_format = col_formats[c_i]
            if c_i in yes_no_cols:
                c.alignment = Alignment(horizontal="center")
                if v == "No":
                    c.fill, c.font = bad_fill, bad_font
            if ok_col and c_i == ok_col and v == "OK":
                c.font = Font(color=FONT_OK)
    ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{max(4, 4 + len(rows))}"


def _py(v):
    """pandas value -> plain Python value for openpyxl (NaN / NaT -> None)."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return None
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    return v


def write_report(out_path, report_date, key, sections, exceptions, m):
    wb = Workbook()
    write_summary(wb.active, report_date, key, sections)
    wb.active.title = "Summary"

    yn = lambda b: "Yes" if b else "No"
    # Maplogiq Status / Approved are only shown where the meter is on Maplogiq
    ex_rows = [[r.meter, r.stock_ip, r.username, yn(r.on_transact), yn(r.on_maplogiq), yn(r.on_hes),
                r.hes_state, r.hes_ip, yn(r.ip_match), r.issue,
                r.maplogiq_status if r.on_maplogiq else "",
                _py(r.maplogiq_approved) if r.on_maplogiq else None] for r in exceptions.itertuples()]
    ws = wb.create_sheet("Stock_Exceptions")
    write_table(ws, "Stock meters needing attention",
                "Stock meters missing from Transact, Maplogiq or HES, or whose HES IP differs from the Stock assigned "
                "IP. Maplogiq Status and Approved date are shown where the meter is on Maplogiq "
                "(blank = not approved yet).",
                ["Meter", "Assigned IP (Stock)", "Username", "On Transact", "On Maplogiq", "On HES",
                 "HES Meter State", "HES IP", "IP Matches", "Issue", "Maplogiq Status", "Maplogiq Approved"],
                ex_rows, [15, 18, 26, 12, 12, 10, 16, 16, 11, 46, 16, 20],
                yes_no_cols=(4, 5, 6, 9), col_formats={12: DATE_FMT})

    mc_rows = [[r.meter, r.registered_by, yn(r.on_transact), yn(r.on_hes), yn(r.in_stock),
                r.hes_state, r.hes_ip, r.stock_ip, r.result, r.captured_as,
                _py(r.gps_lat), _py(r.gps_lon)] for r in m.itertuples()]
    ws = wb.create_sheet("Maplogiq_Check")
    write_table(ws, "Maplogiq meters vs Transact, HES and Stock",
                "Every meter captured on Maplogiq - from the Smart Meter Number, or the Meter Number for Meter "
                "Already Replaced where the task was not completed. GPS = where the job card was completed.",
                ["Meter Number", "Registered By", "On Transact", "On HES", "In Stock",
                 "HES Meter State", "HES IP", "Stock Assigned IP", "Result", "Captured As", "GPS Lat", "GPS Lon"],
                mc_rows, [15, 26, 12, 10, 10, 16, 16, 18, 38, 24, 13, 13],
                yes_no_cols=(3, 4, 5), ok_col=9, col_formats={11: GPS_FMT, 12: GPS_FMT})
    wb.save(out_path)


def print_summary(report_date, key, sections):
    print(f"\nDaily Meter Reconciliation - HES data as at {report_date}\n" + "=" * 72)
    for k in key:
        print(" *", k)
    for title, kind, rows in sections:
        print(f"\n{title}\n" + "-" * 72)
        for rec in rows:
            if kind == "q":
                name, total, found, missing = rec
                extra = "" if found is None else f" found {found:>6,} missing {missing:>6,}"
                print(f" {name:<46}{total:>8,}{extra}")
            else:
                check, count, pct, expected, status, _ = rec
                p = "" if pct is None else f"{pct:>7.1%}"
                print(f" {check:<46}{count:>8,} {p:>8} [{status}]")


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser(description="Stock vs Transact / Maplogiq / HES daily reconciliation")
    ap.add_argument("workbook", nargs="?", help="Daily workbook with Stock, Transact, Maplogiq and HES sheets")
    ap.add_argument("--stock", help="Stock file (.xlsx/.csv) if separate from the workbook")
    ap.add_argument("--transact", help="Transact file (.xlsx/.csv) if separate")
    ap.add_argument("--maplogiq", help="Maplogiq file (.xlsx/.csv) if separate")
    ap.add_argument("--hes", help="HES file (.xlsx/.csv) if separate")
    ap.add_argument("--out", help="Output report path (default: next to the workbook)")
    args = ap.parse_args()

    paths = {k: Path(getattr(args, k) or args.workbook or "") for k in SHEETS}
    for k, p in paths.items():
        if not p.name or not p.exists():
            ap.error(f"No readable file for {k}: give the daily workbook or --{k} FILE")

    print("Reading data...")
    stock = load_stock(paths["stock"], SHEETS["stock"])
    transact = load_transact(paths["transact"], SHEETS["transact"])
    maplogiq, map_no_meter = load_maplogiq(paths["maplogiq"], SHEETS["maplogiq"])
    hes = load_hes(paths["hes"], SHEETS["hes"])

    for name, df in (("Stock", stock), ("Transact", transact), ("Maplogiq", maplogiq), ("HES", hes)):
        d = int(df["meter"].duplicated().sum())
        if d:
            print(f" WARNING: {d} duplicate meter number(s) in {name} - first occurrence is used.")

    s, exceptions, m, sets = reconcile(stock, transact, maplogiq, hes, map_no_meter)
    # "Meters in system" for Maplogiq = every meter captured (Smart Meter Number + Meter Already Replaced)
    raw_counts = {"transact": len(transact), "maplogiq": len(m), "hes": len(hes)}
    key, sections = build_summary(s, m, sets, raw_counts)

    dates = pd.to_datetime(hes["hes_date"], errors="coerce", format="%Y/%m/%d")
    report_date = dates.max().strftime("%d %b %Y") if dates.notna().any() else "n/a"

    out = Path(args.out) if args.out else paths["stock"].with_name(f"Reconciliation_Summary_{report_date}.xlsx")
    write_report(out, report_date, key, sections, exceptions, m)
    print_summary(report_date, key, sections)
    print(f"\nReport saved: {out}")


if __name__ == "__main__":
    main()