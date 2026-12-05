"""
Daily FX rate updater — GitHub repo version.

Fetches SGD/USD, SGD/EUR, USD/RMB, SGD/GBP and appends them as a new row at
the bottom of the xlsx file, which lives in this same repo. Also copies down
column E's formula (a derived RMB calculation, not a fetched rate) from the
row above, so it doesn't go blank on newly-added rows. GitHub Actions commits
the change back automatically after this script runs. No cloud auth needed.

Conventions (confirmed against the tracker's historical data):
  - SGD/USD column = amount of SGD for 1 USD  (e.g. ~1.27)
  - SGD/EUR column = amount of SGD for 1 EUR  (e.g. ~1.47)
  - USD/RMB column = amount of RMB for 1 USD  (e.g. ~7.1)
  - SGD/GBP column = amount of SGD for 1 GBP  (e.g. ~1.70)
  - Column E = a formula referencing column D, not a fetched value; copied
    down (not recalculated) for each new row.

Row dating (fixed 2026-09-13):
  The row written each day is dated using the ACTUAL SINGAPORE CALENDAR DAY
  the job runs for — not whatever date Frankfurter's API stamps on its own
  "latest" rate. The API is only used as a rate SOURCE, never as the row's
  date.

Self-healing gaps (added 2026-12-05):
  GitHub starts scheduled runs at unpredictable times and sometimes skips a
  day (e.g. a run slipping past midnight SGT). Before writing today's row,
  the script now fills every missing SGT day between the last row and today.
  A missing day D gets the ECB rate published on D-1 (Frankfurter's
  historical endpoint for D-1, which returns the latest fix on or before
  that date) — the same rate a normal morning run on D would have written.
  Capped at MAX_BACKFILL_DAYS per run.
"""

import sys
import copy
import datetime
import re
import requests
import openpyxl
from openpyxl.worksheet.views import Selection
from zoneinfo import ZoneInfo

FILE_PATH = "SGDUSD_Tracker.xlsx"
SHEET_NAME = "new"
DATE_COL_IDX = 1
RATE_COL_IDXS = [2, 3, 4, 6]  # B, C, D, F = SGD/USD, SGD/EUR, USD/RMB, SGD/GBP
FORMULA_COL_IDX = 5  # E — copied down as a formula, not a fetched value
SGT = ZoneInfo("Asia/Singapore")
API = "https://api.frankfurter.dev/v1"
MAX_BACKFILL_DAYS = 31


def sgt_today():
    return datetime.datetime.now(SGT).date()


def as_date(value):
    """Normalise a cell value to datetime.date (or None)."""
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    return None


def fetch_rates(on_date=None):
    """Rates from Frankfurter. on_date=None -> latest; else that date's fix
    (or the latest fix before it, for weekends/holidays)."""
    endpoint = f"{API}/{on_date.isoformat()}" if on_date else f"{API}/latest"

    r1 = requests.get(endpoint, params={"base": "USD", "symbols": "SGD,CNY"}, timeout=30)
    r1.raise_for_status()
    j1 = r1.json()
    d1 = j1["rates"]

    r2 = requests.get(endpoint, params={"base": "EUR", "symbols": "SGD"}, timeout=30)
    r2.raise_for_status()
    d2 = r2.json()["rates"]

    r3 = requests.get(endpoint, params={"base": "GBP", "symbols": "SGD"}, timeout=30)
    r3.raise_for_status()
    d3 = r3.json()["rates"]

    api_rate_date = datetime.date.fromisoformat(j1["date"])
    return [d1["SGD"], d2["SGD"], d1["CNY"], d3["SGD"]], api_rate_date


def find_row_for_date(file_path, sheet_name, target_date):
    """Returns (row, found_existing, last_filled_date)."""
    wb_values = openpyxl.load_workbook(file_path, data_only=True)
    ws_values = wb_values[sheet_name]

    last_filled_row = 1
    last_filled_date = None
    for row in range(2, ws_values.max_row + 1):
        cell_value = ws_values.cell(row=row, column=DATE_COL_IDX).value
        if cell_value is None:
            continue
        last_filled_row = row
        cell_date = as_date(cell_value)
        last_filled_date = cell_date
        if cell_date == target_date:
            return row, True, last_filled_date
    return last_filled_row + 1, False, last_filled_date


def scroll_to_row(ws, row):
    cell_ref = f"A{row}"
    ws.sheet_view.selection = [Selection(activeCell=cell_ref, sqref=cell_ref)]
    ws.sheet_view.topLeftCell = f"A{max(row - 15, 1)}"


TEMPLATE_ROW = 2


def copy_style(source_cell, target_cell, fallback_cell=None):
    style_source = source_cell
    if fallback_cell is not None and source_cell.number_format == "General":
        style_source = fallback_cell

    target_cell.font = copy.copy(style_source.font)
    target_cell.alignment = copy.copy(style_source.alignment)
    target_cell.number_format = style_source.number_format
    target_cell.border = copy.copy(style_source.border)
    target_cell.fill = copy.copy(style_source.fill)


def copy_formula_down(ws, row, col_idx):
    """Copies the formula from the cell above into this cell, rewriting any
    row references it contains to point at this row instead."""
    source_cell = ws.cell(row=row - 1, column=col_idx)
    if not isinstance(source_cell.value, str) or not source_cell.value.startswith("="):
        return
    prev_row = row - 1
    new_formula = re.sub(rf"([A-Z]+){prev_row}\b", rf"\g<1>{row}", source_cell.value)
    target_cell = ws.cell(row=row, column=col_idx, value=new_formula)
    copy_style(source_cell, target_cell)


def write_row(ws, row, day, rates):
    date_cell = ws.cell(row=row, column=DATE_COL_IDX, value=datetime.datetime.combine(day, datetime.time()))
    style_source_row = row - 1 if row > 2 else TEMPLATE_ROW
    copy_style(ws.cell(row=style_source_row, column=DATE_COL_IDX), date_cell, ws.cell(row=TEMPLATE_ROW, column=DATE_COL_IDX))
    for col_idx, value in zip(RATE_COL_IDXS, rates):
        cell = ws.cell(row=row, column=col_idx, value=value)
        copy_style(ws.cell(row=row - 1, column=col_idx), cell, ws.cell(row=TEMPLATE_ROW, column=col_idx))
    if row > 2:
        copy_formula_down(ws, row, FORMULA_COL_IDX)


def main():
    print("Fetching rates...")
    rates, api_rate_date = fetch_rates()
    target_date = sgt_today()
    print(f"Rates sourced from Frankfurter (API date {api_rate_date}); writing under SGT date {target_date}")

    row, found_existing, last_date = find_row_for_date(FILE_PATH, SHEET_NAME, target_date)
    print(f"Target row: {row} (pre-filled: {found_existing}); last dated row: {last_date}")

    wb = openpyxl.load_workbook(FILE_PATH)
    ws = wb[SHEET_NAME]

    if not found_existing and last_date is not None and last_date < target_date:
        gap_days = (target_date - last_date).days - 1
        if gap_days > MAX_BACKFILL_DAYS:
            print(f"WARNING: {gap_days} missing days; only backfilling the last {MAX_BACKFILL_DAYS}")
        first_gap = max(last_date + datetime.timedelta(days=1),
                        target_date - datetime.timedelta(days=MAX_BACKFILL_DAYS))
        day = first_gap
        while day < target_date:
            gap_rates, gap_api_date = fetch_rates(on_date=day - datetime.timedelta(days=1))
            print(f"Backfilling missing day {day} in row {row} with ECB fix of {gap_api_date}")
            write_row(ws, row, day, gap_rates)
            row += 1
            day += datetime.timedelta(days=1)

    print(f"Writing {target_date} to row {row}...")
    write_row(ws, row, target_date, rates)

    scroll_to_row(ws, row)
    wb.save(FILE_PATH)
    print("Done.")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"ERROR: {e}", file=sys.stderr)
        sys.exit(1)
