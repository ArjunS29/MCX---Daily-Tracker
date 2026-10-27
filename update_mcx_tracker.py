"""
MCX Daily Volume Tracker - automatic updater
============================================

What this script does, in plain English:

  1. Opens the tracker workbook and finds the last date already in the "Raw" sheet[cite: 3].
  2. Downloads MCX's date-wise turnover data (the same table you copy from
     mcxindia.com > Market Data > Historical Data) for every trading day after that[cite: 3].
  3. Safety check: it also downloads the last day that is ALREADY in Raw and
     compares it with what is in the workbook[cite: 3]. If they don't match, it stops
     without touching the file (so a change on MCX's website can never corrupt
     your workbook)[cite: 3].
  4. Pastes the new rows at the bottom of "Raw", in the same format[cite: 3].
  5. "Drags down" one row per new day in: Daily data, Weekly, Option Daily - Detail,
     Futures Daily - Detail, Options Daily - Concise, Futures Daily - Concise[cite: 3].
     New rows copy the formulas and formatting of the row above, exactly like
     Excel's fill-down[cite: 3].
  6. When a new month starts, inserts a row for it in the four monthly sheets
     (like Excel's "Insert row", so every formula below moves correctly), and when
     a quarter's last month starts, adds the quarter row (e.g. Q3FY27)[cite: 3].
  7. Saves the workbook[cite: 3]. Excel recalculates all formulas when you open it[cite: 1, 3].

How to run it on your own computer[cite: 3]:
    pip install -r requirements.txt[cite: 4]
    python update_mcx_tracker.py                      # normal daily update[cite: 3]
    python update_mcx_tracker.py --verify 2026-10-19  # only test MCX download vs Raw[cite: 3]
"""

from __future__ import annotations

import argparse
import calendar
import copy
import datetime as dt
import json
import re
import sys
import time
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter, range_boundaries

# ----------------------------------------------------------------------------
# Settings you might want to change
# ----------------------------------------------------------------------------
WORKBOOK = Path("data/Contract_wise_Daily_Option_Volumes_Tracker.xlsx")[cite: 1]

RAW = "Raw"
# Daily sheets: (sheet name, date column, is the date written as =<cell above>+N ?)
DAILY_SHEETS = [
    ("Daily data", "B", True),
    ("Option Daily - Detail", "E", True),
    ("Futures Daily - Detail", "E", True),
    ("Weekly", "B", False),                   # dates come from 'Daily data'
    ("Options Daily - Concise", "D", False),  # dates come from 'Option Daily - Detail'
    ("Futures Daily - Concise", "E", False),  # dates come from 'Futures Daily - Detail'
]
# Monthly sheets. Detail sheets come first because the Concise sheets read from them.
MONTHLY_SHEETS = [
    "Futures Monthly - Detail",
    "Option - Monthly - Detail",
    "Futures monthly - Concise",
    "Options Monthly - Concise",
]
MONTHLY_LABEL_COL = "E"
MONTHLY_FIRST_ROW = 4

IST = dt.timezone(dt.timedelta(hours=5, minutes=30))
MCX_PAGE = "https://www.mcxindia.com/market-data/historical-data"
MCX_API = "https://www.mcxindia.com/backpage.aspx/GetHistoricalDataDetails"

INSTRUMENTS = {"FUTCOM", "FUTIDX", "OPTFUT", "OPTIDX", "OPTCOM"}


def log(msg: str) -> None:
    print(msg, flush=True)


# ============================================================================
# 1. DOWNLOADING FROM MCX
# ============================================================================
def _parse_mcx_date(v) -> dt.date:
    """MCX sends dates either as '/Date(1729276200000)/' or as text like '19 Oct 2026'."""
    if isinstance(v, (dt.date, dt.datetime)):
        return v if isinstance(v, dt.date) and not isinstance(v, dt.datetime) else v.date()
    s = str(v).strip()
    m = re.match(r"/Date\((-?\d+)", s)
    if m:
        return dt.datetime.fromtimestamp(int(m.group(1)) / 1000, tz=IST).date()
    for fmt in ("%d %b %Y", "%d-%b-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y%m%d",
                "%m/%d/%Y %I:%M:%S %p", "%Y-%m-%dT%H:%M:%S", "%d %B %Y", "%b %d %Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Could not understand MCX date value: {v!r}")


def _num(v):
    """Turn MCX numbers ('1,234.50', 1234.5, '-', None) into Python numbers or '-'."""
    if v is None:
        return "-"
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() else float(v)
    s = str(v).replace(",", "").strip()
    if s in ("", "-", "--", "NA", "null"):
        return "-"
    f = float(s)
    return int(f) if f.is_integer() else f


def _pick_columns(records: list[dict]) -> dict:
    """
    Work out which MCX field is which Raw column. Text columns are recognised by
    their contents (e.g. the field holding FUTCOM/OPTFUT is the instrument type),
    number columns by their names. Prints the mapping so it can be checked.
    """
    keys = [k for k in records[0].keys() if k != "__type"]
    sample = records[: min(len(records), 400)]

    def values(k):
        return {str(r.get(k, "")).strip().upper() for r in sample}

    mapping = {}
    for k in keys:
        vals = values(k)
        if vals and vals <= INSTRUMENTS | {""}:
            mapping["instrument"] = k
        elif vals & {"BULLION", "ENERGY", "BASE METALS", "AGRO COMMODITIES"}:
            mapping["segment"] = k
        elif vals & {"GOLD", "CRUDEOIL", "SILVER", "NATURALGAS"} and "commodity" not in mapping:
            mapping["commodity"] = k
    lk = {k: k.lower().replace(" ", "").replace("_", "") for k in keys}
    for k, l in lk.items():
        if l in ("date", "tradedate", "tradingdate") or (l.endswith("date") and "date" not in mapping
                                                           and "expiry" not in l):
            mapping.setdefault("date", k)
        if "premium" in l:
            mapping["premium"] = k
        elif "avg" in l or "average" in l:
            mapping["avg"] = k
        elif ("contract" in l or "lot" in l or "volume" in l) and "value" not in l:
            mapping.setdefault("lots", k)
        elif "value" in l or "turnover" in l:
            mapping.setdefault("value", k)
    missing = {"date", "instrument", "segment", "commodity", "lots", "value", "premium"} - set(mapping)
    log(f"MCX fields received: {keys}")
    log(f"Field mapping used : {mapping}")
    if missing:
        raise RuntimeError(f"Could not identify these MCX fields: {sorted(missing)}. "
                           f"Sample record: {json.dumps(records[0], default=str)[:600]}")
    return mapping


def fetch_mcx(start: dt.date, end: dt.date) -> list[dict]:
    """Download date-wise turnover for every commodity & instrument between two dates using curl_cffi for browser impersonation."""
    from curl_cffi import requests

    session = requests.Session()
    try:  # visit the page first so MCX sets its cookies, mimicking a real browser session
        session.get(MCX_PAGE, impersonate="chrome", timeout=30)
    except Exception as e:  # noqa: BLE001
        log(f"(warning) could not open MCX page first: {e}")
        
    headers = {
        "Accept": "application/json, text/javascript, */*; q=0.01",
        "Content-Type": "application/json; charset=UTF-8",
        "X-Requested-With": "XMLHttpRequest",
        "Origin": "https://www.mcxindia.com",
        "Referer": MCX_PAGE,
    }
    payload = {
        "GroupBy": "D", "Segment": "ALL", "CommodityHead": "ALL", "Commodity": "ALL",
        "Startdate": start.strftime("%Y%m%d"), "EndDate": end.strftime("%Y%m%d"),
        "InstrumentName": "ALL",
    }
    last_err = None
    for attempt in range(1, 4):
        try:
            resp = session.post(MCX_API, headers=headers, data=json.dumps(payload), impersonate="chrome", timeout=60)
            resp.raise_for_status()
            data = resp.json()["d"]
            records = data["Data"] if isinstance(data, dict) else data
            break
        except Exception as e:  # noqa: BLE001
            last_err = e
            log(f"MCX download attempt {attempt} failed: {e}")
            time.sleep(10 * attempt)
    else:
        raise RuntimeError(f"MCX download failed after 3 attempts: {last_err}")

    if not records:
        return []
    m = _pick_columns(records)
    rows = []
    for r in records:
        inst = str(r[m["instrument"]]).strip().upper()
        lots = _num(r[m["lots"]])
        prem = _num(r[m["premium"]])
        # Raw shows '-' as premium for futures, and for option rows with no trades
        if inst.startswith("FUT") or (prem == 0 and lots in (0, "-")):
            prem = "-"
        rows.append({
            "instrument": inst,
            "date": _parse_mcx_date(r[m["date"]]),
            "segment": str(r[m["segment"]]).strip(),
            "commodity": str(r[m["commodity"]]).strip(),
            "lots": 0 if lots == "-" else lots,
            "value": 0 if _num(r[m["value"]]) == "-" else _num(r[m["value"]]),
            "avg": _num(r[m["avg"]]) if "avg" in m else 0,
            "premium": prem,
        })
    # Same order as MCX's website table / your Raw sheet: date, segment, commodity
    rows.sort(key=lambda x: (x["date"], x["segment"], x["commodity"]))
    return rows


def load_rows_from_file(path: str) -> list[dict]:
    """Offline mode: read rows from a CSV/XLSX laid out like the Raw sheet (columns B..I)[cite: 3]."""
    import pandas as pd
    df = pd.read_csv(path) if path.lower().endswith(".csv") else pd.read_excel(path)
    df.columns = [c.strip() for c in df.columns]
    out = []
    for _, r in df.iterrows():
        out.append({
            "instrument": str(r["Instrument Type"]).strip(),
            "date": pd.to_datetime(r["Date"]).date(),
            "segment": str(r["Segment"]).strip(),
            "commodity": str(r["Commodity"]).strip(),
            "lots": _num(r["Traded Contract(Lots)"]),
            "value": _num(r["Total Value (Lacs)"]),
            "avg": _num(r["Avg Daily Turnover (Lacs)"]),
            "premium": _num(r["Premium Value (Lacs)"]),
        })
    return out


# ============================================================================
# 2. FORMULA HELPERS
# ============================================================================
CELL_RE = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")


def _split_sheet(ref: str):
    if "!" in ref:
        sheet, addr = ref.rsplit("!", 1)
        return sheet, addr
    return None, ref


def _sheet_name(prefix: str) -> str:
    p = prefix
    if p.startswith("'") and p.endswith("'"):
        p = p[1:-1].replace("''", "'")
    return p


def shift_formula_rows(formula: str, host_sheet: str, target_sheet: str, at_row: int, by: int = 1) -> str:
    """Excel 'Insert row' behaviour: every reference to target_sheet at row >= at_row moves down[cite: 3]."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula
    tok = Tokenizer(formula)
    changed = False
    out = ["="]
    for t in tok.items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            prefix, addr = _split_sheet(t.value)
            sheet = _sheet_name(prefix) if prefix else host_sheet
            if sheet == target_sheet:
                def bump(m):
                    r = int(m.group(4))
                    return f"{m.group(1)}{m.group(2)}{m.group(3)}{r + by if r >= at_row else r}"
                new_addr = CELL_RE.sub(bump, addr)
                if re.fullmatch(r"\$?\d+:\$?\d+", addr):  # whole-row reference like 5:7
                    new_addr = re.sub(r"(\$?)(\d+)",
                                      lambda m: f"{m.group(1)}{int(m.group(2)) + by if int(m.group(2)) >= at_row else m.group(2)}",
                                      addr)
                if new_addr != addr:
                    changed = True
                out.append((prefix + "!" if prefix else "") + new_addr)
                continue
        out.append(t.value)
    return "".join(out) if changed else formula


def _shift_sqref(sqref: str, at_row: int, by: int = 1) -> str:
    parts = []
    for rng in str(sqref).split():
        c1, r1, c2, r2 = range_boundaries(rng)
        r1 = r1 + by if r1 >= at_row else r1
        r2 = r2 + by if r2 >= at_row else r2
        parts.append(_rng(c1, r1, c2, r2))
    return " ".join(parts)


def _rng(c1, r1, c2, r2):
    a = f"{get_column_letter(c1)}{r1}"
    b = f"{get_column_letter(c2)}{r2}"
    return a if a == b else f"{a}:{b}"


def _rebuild_cf(ws, fn):
    """Rebuild a sheet's conditional formatting, passing each range through fn(sqref)->sqref[cite: 3]."""
    old = ws.conditional_formatting
    new = ConditionalFormattingList()
    for cf in old:
        new_sqref = fn(str(cf.sqref))
        for rule in cf.rules:
            new.add(new_sqref, rule)
    ws.conditional_formatting = new


def insert_row(wb, ws, at_row: int) -> None:
    """Insert a blank row above `at_row`, exactly like Excel's Insert > Row[cite: 3]."""
    title = ws.title
    # row heights / row-level formats move down with their rows
    dims = {r: d for r, d in list(ws.row_dimensions.items()) if r >= at_row}
    for r in dims:
        del ws.row_dimensions[r]
    ws.insert_rows(at_row, 1)  # moves cells (values + formats), incl. merged-cell parts
    for r, d in dims.items():
        d.index = r + 1
        ws.row_dimensions[r + 1] = d
    # merged areas below the new row move down too
    for mcr in ws.merged_cells.ranges:
        if mcr.min_row >= at_row:
            mcr.shift(0, 1)
        elif mcr.max_row >= at_row:
            mcr.expand(down=1)
    _rebuild_cf(ws, lambda s: _shift_sqref(s, at_row))
    # Fix every formula in the workbook that points at this sheet
    quoted = f"'{title}'!"
    plain = f"{title}!"
    for other in wb.worksheets:
        for cell in other._cells.values():
            v = cell.value
            if not (isinstance(v, str) and v.startswith("=")):
                continue
            if other is ws or quoted in v or plain in v:
                cell.value = shift_formula_rows(v, other.title, title, at_row)
    # Defined names / filters / print areas that live on this sheet
    for name, dn in list(ws.defined_names.items()):
        dn.attr_text = shift_formula_rows("=" + dn.attr_text, title, title, at_row)[1:]
    if ws.auto_filter.ref:
        ws.auto_filter.ref = _shift_sqref(ws.auto_filter.ref, at_row)


def copy_row_down(ws, src_row: int, dst_row: int, overrides: dict | None = None) -> None:
    """
    Excel 'fill down' from src_row to dst_row: copies every formula (with references
    moved down), every value, and every cell format. `overrides` = {column letter: value}[cite: 3].
    """
    overrides = overrides or {}
    src_cells = [c for (r, _), c in ws._cells.items() if r == src_row]
    for src in src_cells:
        col = src.column_letter
        dst = ws.cell(row=dst_row, column=src.column)
        if src.has_style:
            dst._style = copy.copy(src._style)
        if col in overrides:
            dst.value = overrides[col]
        elif isinstance(src.value, str) and src.value.startswith("="):
            dst.value = Translator(src.value, origin=src.coordinate).translate_formula(dst.coordinate)
        else:
            dst.value = src.value
    if ws.row_dimensions[src_row].height is not None:
        ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height


def extend_cf_like_fill_down(ws, src_row: int, dst_row: int) -> None:
    """Excel's fill-down also copies conditional formatting: ranges that end on the
    source row grow to include the new row. Ranges that don't reach it are untouched[cite: 3]."""
    def fn(sqref):
        parts = []
        for rng in sqref.split():
            c1, r1, c2, r2 = range_boundaries(rng)
            if r2 == src_row and r1 <= src_row:
                r2 = dst_row
            parts.append(_rng(c1, r1, c2, r2))
        return " ".join(parts)
    _rebuild_cf(ws, fn)


# ============================================================================
# 3. READING THE WORKBOOK
# ============================================================================
DATE_CHAIN_RE = re.compile(r"^=(?:('[^']+'|[A-Za-z0-9_ ]+)!)?\$?([A-Z]{1,3})\$?(\d+)(?:\s*\+\s*(\d+))?$")


def resolve_date(wb, sheet: str, coord: str) -> dt.date | None:
    """Find the date shown in a cell, following chains like =B623+3 or ='Daily data'!B624[cite: 3]."""
    offset = 0
    for _ in range(5000):
        v = wb[sheet][coord].value
        if isinstance(v, dt.datetime):
            return (v + dt.timedelta(days=offset)).date()
        if isinstance(v, dt.date):
            return v + dt.timedelta(days=offset)
        if not isinstance(v, str):
            return None
        m = DATE_CHAIN_RE.match(v.strip())
        if not m:
            return None
        if m.group(1):
            sheet = _sheet_name(m.group(1))
        coord = f"{m.group(2)}{m.group(3)}"
        offset += int(m.group(4) or 0)
    return None


def last_filled_row(ws, col: str, start: int = 1) -> int:
    rows = [r for (r, c), cell in ws._cells.items()
            if c == openpyxl.utils.column_index_from_string(col) and r >= start and cell.value not in (None, "")]
    return max(rows) if rows else 0


def raw_dates(ws) -> list[dt.date]:
    out = set()
    for (r, c), cell in ws._cells.items():
        if c == 3 and r > 1 and isinstance(cell.value, (dt.datetime, dt.date)):
            out.add(cell.value.date() if isinstance(cell.value, dt.datetime) else cell.value)
    return sorted(out)


def raw_rows_for(ws, day: dt.date) -> list[dict]:
    out = []
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, 3).value
        if isinstance(v, dt.datetime) and v.date() == day:
            g = lambda c: ws.cell(r, c).value  # noqa: E731
            out.append({"instrument": g(2), "segment": g(4), "commodity": g(5),
                        "lots": g(6), "value": g(7), "avg": g(8), "premium": g(9)})
    return out


def month_label(d: dt.date) -> str:
    return d.strftime("%b-%y")  # same as Excel TEXT(date,"MMM-YY"), e.g. Oct-26


def _label_to_month(v) -> tuple[int, int] | None:
    if isinstance(v, (dt.datetime, dt.date)):
        return (v.year, v.month)
    if isinstance(v, str):
        try:
            d = dt.datetime.strptime(v.strip(), "%b-%y")
            return (d.year, d.month)
        except ValueError:
            return None
    return None


def quarter_of(y: int, m: int) -> str:
    fy = y + 1 if m >= 4 else y
    q = {4: 1, 5: 1, 6: 1, 7: 2, 8: 2, 9: 2, 10: 3, 11: 3, 12: 3, 1: 4, 2: 4, 3: 4}[m]
    return f"Q{q}FY{fy % 100:02d}"


# ============================================================================
# 4. VERIFY: does MCX data match what is already in Raw?
# ============================================================================
def compare_day(fetched: list[dict], existing: list[dict], day: dt.date) -> list[str]:
    def key(r):
        return (str(r["instrument"]).upper(), str(r["commodity"]).upper())

    def n(x):
        return 0.0 if x in ("-", None, "") else float(x)

    a = {key(r): r for r in fetched if r.get("date", day) == day}
    b = {key(r): r for r in existing}
    problems = []
    if not a:
        return [f"MCX returned no rows for {day}"]
    for k in sorted(set(a) | set(b)):
        if k not in a:
            if n(b[k]["lots"]) or n(b[k]["value"]):
                problems.append(f"{k}: in workbook but not in MCX download")
            continue
        if k not in b:
            if n(a[k]["lots"]) or n(a[k]["value"]):
                problems.append(f"{k}: in MCX download but not in workbook")
            continue
        for f in ("lots", "value", "premium"):
            x, y = n(a[k][f]), n(b[k][f])
            if abs(x - y) > max(0.02, 0.0005 * abs(y)):
                problems.append(f"{k} {f}: MCX={a[k][f]} workbook={b[k][f]}")
        if str(a[k]["segment"]).upper() != str(b[k]["segment"]).upper():
            problems.append(f"{k} segment: MCX={a[k]['segment']} workbook={b[k]['segment']}")
    return problems


# ============================================================================
# 5. UPDATING THE WORKBOOK
# ============================================================================
def append_raw(ws, rows: list[dict]) -> None:
    tmpl = last_filled_row(ws, "C", 2)
    r = tmpl
    for row in rows:
        r += 1
        vals = {
            "A": f'=TEXT(C{r},"MMM-YY")',
            "B": row["instrument"],
            "C": dt.datetime.combine(row["date"], dt.time()),
            "D": row["segment"],
            "E": row["commodity"],
            "F": row["lots"],
            "G": row["value"],
            "H": row["avg"] if row["avg"] != "-" else "-",
            "I": row["premium"],
        }
        for col, v in vals.items():
            src = ws[f"{col}{tmpl}"]
            dst = ws[f"{col}{r}"]
            dst.value = v
            if src.has_style:
                dst._style = copy.copy(src._style)
    log(f"Raw: added {len(rows)} rows (rows {tmpl + 1}-{r})")


def extend_daily_sheets(wb, all_dates: list[dt.date]) -> None:
    for sheet, col, is_chain in DAILY_SHEETS:
        ws = wb[sheet]
        last = last_filled_row(ws, col)
        last_date = resolve_date(wb, sheet, f"{col}{last}")
        if last_date is None:
            raise RuntimeError(f"Could not read the last date in '{sheet}'!{col}{last}")
        new_dates = [d for d in all_dates if d > last_date]
        prev = last_date
        for d in new_dates:
            src, dst = last, last + 1
            overrides = {}
            if is_chain:
                overrides[col] = f"={col}{src}+{(d - prev).days}"
            copy_row_down(ws, src, dst, overrides)
            extend_cf_like_fill_down(ws, src, dst)
            last, prev = dst, d
        if new_dates:
            log(f"{sheet}: added {len(new_dates)} row(s) up to row {last}")
        # sanity: the follower sheets must land on the same dates
        check = resolve_date(wb, sheet, f"{col}{last}")
        if all_dates and check != max(all_dates):
            raise RuntimeError(f"'{sheet}' last date is {check}, expected {max(all_dates)}")


def _month_block(ws) -> tuple[int, list[tuple[int, int]]]:
    """Rows of the monthly block (row 4 down to the first blank label)[cite: 3]."""
    r = MONTHLY_FIRST_ROW
    months = []
    while True:
        m = _label_to_month(ws[f"{MONTHLY_LABEL_COL}{r}"].value)
        if m is None:
            break
        months.append(m)
        r += 1
    return r - 1, months


def _quarter_rows(ws) -> list[int]:
    out = []
    for (r, c), cell in ws._cells.items():
        if c == 5 and isinstance(cell.value, str) and re.fullmatch(r"Q[1-4]FY\d\d", cell.value.strip()):
            out.append(r)
    return sorted(out)


AVG_RE = re.compile(r"AVERAGE\((\$?)([A-Z]{1,3})\$?\d+(?::\$?[A-Z]{1,3}\$?\d+|(?:\s*,\s*\$?[A-Z]{1,3}\$?\d+)+)\)")


def extend_monthly_sheets(wb, all_dates: list[dt.date]) -> None:
    needed = sorted({(d.year, d.month) for d in all_dates})
    for ym in needed:
        # 1) insert the new month row in every monthly sheet that doesn't have it yet
        inserted = {}
        for sheet in MONTHLY_SHEETS:
            ws = wb[sheet]
            last, months = _month_block(ws)
            if not months or ym in months or ym < months[-1]:
                continue
            insert_row(wb, ws, last + 1)
            inserted[sheet] = last + 1
        for sheet, row in inserted.items():
            ws = wb[sheet]
            tmpl_label = ws[f"{MONTHLY_LABEL_COL}{row - 1}"].value
            y, m = ym
            if isinstance(tmpl_label, (dt.datetime, dt.date)):
                day = min(tmpl_label.day, calendar.monthrange(y, m)[1])
                label = dt.datetime(y, m, day)
            else:
                label = dt.date(y, m, 1).strftime("%b-%y")
            copy_row_down(ws, row - 1, row, {MONTHLY_LABEL_COL: label})
            shown = label if isinstance(label, str) else label.strftime("%b-%y")
            log(f"{sheet}: inserted month row {shown} at row {row}")

        # 2) if this month is the last month of a quarter, add that quarter's row
        y, m = ym
        if m not in (3, 6, 9, 12) or not inserted:
            continue
        q = quarter_of(y, m)
        q_months = [((y, m - 2)), (y, m - 1), (y, m)]
        q_inserted = {}
        for sheet in MONTHLY_SHEETS:
            ws = wb[sheet]
            qrows = _quarter_rows(ws)
            if not qrows or any(ws[f"E{r}"].value.strip() == q for r in qrows):
                continue
            insert_row(wb, ws, qrows[-1] + 1)
            q_inserted[sheet] = qrows[-1] + 1
        for sheet, row in q_inserted.items():
            ws = wb[sheet]
            first = MONTHLY_FIRST_ROW
            _, months = _month_block(ws)
            mrows = [first + months.index(x) for x in q_months if x in months]
            if len(mrows) != 3:
                log(f"(warning) {sheet}: could not find all 3 months of {q}; quarter row skipped")
                continue
            copy_row_down(ws, row - 1, row, {"E": q})
            for c in [c for (r, _), c in ws._cells.items() if r == row]:
                if isinstance(c.value, str) and "AVERAGE(" in c.value:
                    c.value = AVG_RE.sub(lambda mm: f"AVERAGE({mm.group(1)}{mm.group(2)}{mrows[0]}:"
                                                    f"{mm.group(1)}{mm.group(2)}{mrows[2]})", c.value)
            log(f"{sheet}: added quarter row {q} at row {row}")


def save_workbook(wb, path: Path) -> None:
    wb.calculation.fullCalcOnLoad = True  # Excel recalculates everything when opened[cite: 1, 3]
    tmp = path.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    _restore_hidden_column_widths(tmp, path)
    tmp.unlink()


def _restore_hidden_column_widths(src: Path, dst: Path) -> None:
    """openpyxl drops width="0" on hidden columns; put it back so nothing changes[cite: 3]."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet"):
                text = data.decode("utf-8")
                text = re.sub(r'<col hidden="1" (min="\d+" max="\d+")/>',
                              r'<col width="0" hidden="1" customWidth="1" \1/>', text)
                data = text.encode("utf-8")
            zout.writestr(item, data)


def find_workbook(path: Path) -> Path:
    """Use the given path if it exists; otherwise use the only Excel file in the 'data'
    folder (whatever it is called). Also checks the file really is a normal Excel file[cite: 3]."""
    if not path.exists():
        folder = path.parent if str(path.parent) not in ("", ".") else Path("data")
        if not folder.exists():  # accept 'Data', 'DATA' etc.
            same = [p for p in folder.parent.iterdir() if p.is_dir() and p.name.lower() == folder.name.lower()]
            if same:
                folder = same[0]
        found = sorted(p for p in folder.glob("*") if p.is_file() and ".xls" in p.name.lower()) \
            if folder.exists() else []
        if len(found) == 1:
            log(f"'{path.name}' not found - using the Excel file in '{folder}': {found[0].name}")
            path = found[0]
        else:
            listing = "\n  ".join(str(p) for p in sorted(Path(".").rglob("*"))
                                  if ".git" not in p.parts) or "(empty)"
            raise SystemExit(
                f"PROBLEM: could not find the workbook. Expected one Excel file inside the "
                f"'{folder}' folder, found {len(found)}.\nFiles in the repository:\n  {listing}")
    size = path.stat().st_size
    with open(path, "rb") as f:
        head = f.read(8)
    if head[:2] != b"PK":
        if head[:4] == b"\xd0\xcf\x11\xe0":
            why = ("it is locked/encrypted (e.g. by company information-protection software) "
                   "or saved in the old .xls format. Excel can open it on your laptop, "
                   "but other programs cannot read it.")
        elif size < 1000:
            why = f"it is almost empty ({size} bytes) - the real workbook was not uploaded."
        else:
            why = "its contents are not an Excel workbook."
        raise SystemExit(f"PROBLEM with '{path}' ({size:,} bytes): {why}")
    log(f"Workbook found: {path} ({size / 1e6:.2f} MB) - looks like a normal Excel file.")
    return path


# ============================================================================
# 6. MAIN
# ============================================================================
def main() -> int:
    ap = argparse.ArgumentParser(description="Update the MCX volume tracker workbook.")
    ap.add_argument("--workbook", default=str(WORKBOOK))
    ap.add_argument("--verify", metavar="YYYY-MM-DD",
                    help="Only download this date and compare with Raw; don't change the file.")
    ap.add_argument("--input", metavar="FILE",
                    help="Use a CSV/XLSX laid out like Raw instead of downloading (manual fallback)[cite: 3].")
    ap.add_argument("--include-today", action="store_true",
                    help="Also add today's data (only if you run this after MCX has closed).")
    ap.add_argument("--until", metavar="YYYY-MM-DD",
                    help="Add days up to and including this date (default: yesterday).")
    args = ap.parse_args()

    path = find_workbook(Path(args.workbook))
    log(f"Opening {path} ...")
    wb = openpyxl.load_workbook(path)
    raw = wb[RAW]
    have = raw_dates(raw)
    last = have[-1]
    log(f"Last date in Raw: {last:%d-%b-%Y}")

    today = dt.datetime.now(IST).date()
    if args.verify:
        day = dt.date.fromisoformat(args.verify)
        fetched = load_rows_from_file(args.input) if args.input else fetch_mcx(day, day)
        problems = compare_day(fetched, raw_rows_for(raw, day), day)
        if problems:
            log(f"MISMATCH for {day}:\n  " + "\n  ".join(problems[:40]))
            return 1
        log(f"OK - MCX data for {day} matches the Raw sheet exactly.")
        return 0

    end = today if args.include_today else today - dt.timedelta(days=1)
    if args.until:
        end = dt.date.fromisoformat(args.until)
    if end <= last:
        log("Nothing to do - workbook is already up to date.")
        return 0

    fetched = load_rows_from_file(args.input) if args.input else fetch_mcx(last, end)

    # Safety check against the last day already in the workbook
    if not args.input:
        problems = compare_day(fetched, raw_rows_for(raw, last), last)
        if problems:
            log("STOPPING: MCX data for the last day in Raw doesn't match the workbook, so the "
                "download format may have changed. Nothing was written.\n  " + "\n  ".join(problems[:40]))
            return 1
        log(f"Safety check passed: MCX data for {last} matches Raw.")

    new_rows = [r for r in fetched if last < r["date"] <= end]
    # drop days where MCX shows no trading at all (holidays)
    by_day = {}
    for r in new_rows:
        by_day.setdefault(r["date"], []).append(r)
    by_day = {d: rs for d, rs in by_day.items()
              if any(isinstance(x["lots"], (int, float)) and x["lots"] > 0 for x in rs)}
    if not by_day:
        log("No new trading days published by MCX yet.")
        return 0
    new_rows = [r for d in sorted(by_day) for r in by_day[d]]
    log(f"New trading days: {', '.join(f'{d:%d-%b}' for d in sorted(by_day))}")

    append_raw(raw, new_rows)
    all_dates = raw_dates(raw)
    extend_daily_sheets(wb, all_dates)
    extend_monthly_sheets(wb, sorted(by_day))
    save_workbook(wb, path)
    log(f"Saved {path}. Done.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
