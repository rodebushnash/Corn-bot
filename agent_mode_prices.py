from __future__ import annotations
import re, io, sys
from datetime import date
from pathlib import Path
import requests
import pdfplumber
from openpyxl import load_workbook

EXCEL_PATH = Path("ABM_2294_Futures_Spot_Tracker.xlsx")

COMMODITY       = "Corn"
CONTRACT_MONTH  = "Dec 2025"
CME_SYMBOL      = "ZCZ5"
PREFERRED_LOCS  = ["Columbia", "Kansas City"]
RUN_TZ_NOTICE   = "Logged by agent @ ~7:00 pm CT"

MO_GRAIN_BIDS_PDF = "https://www.ams.usda.gov/mnreports/ams_2932.pdf"

def fetch_pdf_bytes(url: str) -> bytes:
    r = requests.get(url, timeout=30)
    r.raise_for_status()
    return r.content

def parse_corn_settlement_from_pdf(pdf_bytes: bytes) -> float | None:
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        text = "\n".join(page.extract_text() or "" for page in pdf.pages)
    m = re.search(r"CBOT\s+Corn.*?(\d{2,3}(?:\.\d{2})?)\s*\(Dec\s*25\)", text, flags=re.S)
    if m:
        cents = float(m.group(1))
        return round(cents / 100.0, 4)
    return None

def parse_cash_bid_from_pdf(pdf_bytes: bytes, cities: list[str]) -> tuple[str, float] | None:
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        text = "\n".join(page.extract_text() or "" for page in pdf.pages)
    normalized = re.sub(r"[ \t]+", " ", text)
    for city in cities:
        m = re.search(rf"{city}[^\n$]*\$\s?(\d+\.\d+)", normalized, flags=re.IGNORECASE)
        if m:
            return city, float(m.group(1))
    return None

def already_logged(xlsx_path: Path, d: date) -> bool:
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb["Data"]
    iso = d.isoformat()
    last = ws.max_row
    for r in range(last, max(1, last - 200), -1):
        v = ws.cell(row=r, column=1).value
        if not v:
            continue
        if str(v)[:10] == iso:
            return True
        if str(v)[:10] < iso:
            break
    return False

def append_row(xlsx_path: Path, asof: date, fut_last: float | None, prior_settle: float | None,
               spot: float | None, cash_loc: str | None):
    wb = load_workbook(xlsx_path)
    ws = wb["Data"]
    daily_change = (fut_last - prior_settle) if (fut_last and prior_settle) else None
    pct_change  = (fut_last / prior_settle - 1.0) if (fut_last and prior_settle not in (None, 0)) else None
    basis       = (spot - fut_last) if (spot and fut_last) else None
    next_row = ws.max_row + 1
    row = [
        asof.isoformat(), COMMODITY, CONTRACT_MONTH, CME_SYMBOL,
        fut_last, prior_settle, daily_change, pct_change,
        cash_loc or "", spot, basis,
        "USDA MO Grain Bids PDF", "USDA MO Grain Bids PDF",
        f"Agent {RUN_TZ_NOTICE}"
    ]
    for c, v in enumerate(row, start=1):
        ws.cell(row=next_row, column=c, value=v)
    wb.save(xlsx_path)

def main():
    today = date.today()
    if today.weekday() >= 5:
        print("Skip (weekend)."); return
    if not EXCEL_PATH.exists():
        print("Excel not found:", EXCEL_PATH); sys.exit(1)
    if already_logged(EXCEL_PATH, today):
        print("Skip (already logged today)."); return
    pdf_bytes = fetch_pdf_bytes(MO_GRAIN_BIDS_PDF)
    fut_last = parse_corn_settlement_from_pdf(pdf_bytes)
    got = parse_cash_bid_from_pdf(pdf_bytes, PREFERRED_LOCS)
    cash_loc, spot = (got[0], got[1]) if got else (None, None)
    append_row(EXCEL_PATH, today, fut_last, None, spot, cash_loc)
    print("Row appended:", today.isoformat(), fut_last, cash_loc, spot)

if __name__ == "__main__":
    main()
