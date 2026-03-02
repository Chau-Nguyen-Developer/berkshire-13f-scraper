# edgar_13f_scraper.py
# Scrapes the last 15 13F-HR filings for Berkshire Hathaway (CIK: 0001067983)
# from SEC EDGAR and writes each quarter's holdings into its own Excel tab.
# Output: berkshire_13f_filings.xlsx  (ready for Power BI)

# ── Auto-install dependencies ──────────────────────────────────────────────────
import subprocess, sys

for pkg in ["edgartools", "openpyxl", "pandas"]:
    subprocess.check_call([sys.executable, "-m", "pip", "install", pkg, "-q"])

# ── Imports ───────────────────────────────────────────────────────────────────
from edgar import Company, set_identity
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime

# ── Configuration ─────────────────────────────────────────────────────────────
CIK          = "0001067983"          # Berkshire Hathaway Inc.
OUTPUT_FILE  = "berkshire_13f_filings.xlsx"
NUM_FILINGS  = 15

# SEC fair-use policy requires an identity string (name + email).
# Change this to your own name and email before running.
IDENTITY = "DataAnalyst analyst@example.com"

FALLBACK_URL = (
    "https://www.sec.gov/cgi-bin/browse-edgar?"
    f"action=getcompany&CIK={CIK}&type=13F-HR&dateb=&owner=exclude&count=40"
)

# ── Helpers ───────────────────────────────────────────────────────────────────

def period_to_tab_name(period_str: str) -> str:
    """Convert '2024-12-31' -> 'Q4-2024'."""
    try:
        dt = datetime.strptime(str(period_str).strip(), "%Y-%m-%d")
        q  = (dt.month - 1) // 3 + 1
        return f"Q{q}-{dt.year}"
    except ValueError:
        return str(period_str)


def get_holdings(filing_obj) -> pd.DataFrame:
    """
    Return the full holdings DataFrame for a 13F ThirteenF object.

    Tries in order:
      1. report.infotable  -- raw XML table with all 13F columns
         (Issuer, Class, Cusip, Value, PutCall, InvestmentDiscretion,
          OtherManager, SharesPrnAmount, Type, SoleVoting, SharedVoting,
          NonVoting, Ticker)
      2. report.holdings   -- edgartools-aggregated DataFrame (fewer columns)

    Raises ValueError if neither yields data.
    """
    for attr in ("infotable", "holdings"):
        try:
            df = getattr(filing_obj, attr)
            if df is not None and isinstance(df, pd.DataFrame) and len(df) > 0:
                return df.copy()
        except Exception:
            continue
    raise ValueError("No holdings data returned by edgartools")


def auto_width(ws):
    """Set column widths to fit the widest cell content (capped at 60 chars)."""
    for col in ws.columns:
        max_len = max(
            (len(str(cell.value)) for cell in col if cell.value is not None),
            default=10,
        )
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 2, 60)


def style_header(ws, freeze: bool = True):
    """Apply bold + light-blue fill to row 1; optionally freeze the row."""
    fill = PatternFill("solid", fgColor="BDD7EE")
    for cell in ws[1]:
        cell.font      = Font(bold=True)
        cell.fill      = fill
        cell.alignment = Alignment(horizontal="center")
    if freeze:
        ws.freeze_panes = "A2"


def write_holdings_sheet(ws, df: pd.DataFrame):
    """Write a DataFrame to a worksheet with header styling and auto-width."""
    for row in dataframe_to_rows(df, index=False, header=True):
        ws.append(row)
    style_header(ws)
    auto_width(ws)


def write_fallback_sheet(ws, tab_name: str):
    """Write manual Power Query instructions when auto-scraping fails."""
    ws.append(["MANUAL CONNECTION REQUIRED -- use Power Query 'From Web'"])
    ws.append([])
    ws.append(["Filing period:", tab_name])
    ws.append(["URL to connect:", FALLBACK_URL])
    ws.append([])
    ws.append(["Steps to import manually:"])
    ws.append(["1.", "Open Excel and go to:  Data > Get Data > From Web"])
    ws.append(["2.", f"Paste the URL:  {FALLBACK_URL}"])
    ws.append(["3.", "Click OK, then select the relevant table in the Navigator"])
    ws.append(["4.", "Click 'Load' or 'Transform Data' as needed"])

    ws["A1"].font = Font(bold=True, color="FF0000")
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 80


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    sep = "-" * 60
    print(sep)
    print(f"  SEC EDGAR 13F Scraper - Berkshire Hathaway ({CIK})")
    print(sep)
    print(f"  Identity : {IDENTITY}")
    print(f"  Filings  : last {NUM_FILINGS} original 13F-HR (no amendments)")
    print(f"  Output   : {OUTPUT_FILE}")
    print(sep)

    set_identity(IDENTITY)

    # ── Step 1: fetch filing list ─────────────────────────────────────────────
    print("\n[1/3] Fetching filing list from SEC EDGAR ...")
    company  = Company(CIK)
    filings  = company.get_filings(form="13F-HR")

    # Convert to pandas, filter out amendments (13F-HR/A), take latest NUM_FILINGS
    filings_df = filings.to_pandas()
    filings_df = filings_df[filings_df["form"] == "13F-HR"].head(NUM_FILINGS).reset_index(drop=True)
    print(f"      Found {len(filings_df)} original 13F-HR filings.\n")

    # ── Step 2: build workbook ────────────────────────────────────────────────
    wb = Workbook()
    summary_ws = wb.active
    summary_ws.title = "_Summary"
    summary_ws.append(["Tab", "Period of Report", "Filing Date", "Holdings Count", "Status"])

    results = []

    print("[2/3] Scraping each filing ...")
    print()

    for _, row in filings_df.iterrows():
        acc_no       = row["accession_number"]
        period       = str(row.get("reportDate", "unknown"))
        filing_date  = str(row.get("filing_date", "unknown"))
        tab_name     = period_to_tab_name(period)

        try:
            # Retrieve the filing object and parse it
            filing  = filings.get(acc_no)
            report  = filing.obj()
            df      = get_holdings(report)

            # Inject Period as first column for Power BI convenience
            df.insert(0, "Period", tab_name)

            ws = wb.create_sheet(title=tab_name)
            write_holdings_sheet(ws, df)

            result_row = [tab_name, period, filing_date, len(df), "Success"]
            print(f"  OK  {tab_name:<12}  filed: {filing_date}  |  {len(df):>4} rows")

        except Exception as exc:
            ws = wb.create_sheet(title=tab_name)
            write_fallback_sheet(ws, tab_name)

            result_row = [tab_name, period, filing_date, 0, f"Fallback - {exc}"]
            print(f"  --  {tab_name:<12}  filed: {filing_date}  |  FALLBACK ({exc})")

        results.append(result_row)

    # ── Write summary sheet ───────────────────────────────────────────────────
    for r in results:
        summary_ws.append(r)
    style_header(summary_ws)
    auto_width(summary_ws)

    # ── Save ──────────────────────────────────────────────────────────────────
    print(f"\n[3/3] Saving workbook ...")
    wb.save(OUTPUT_FILE)

    ok_count  = sum(1 for r in results if r[4] == "Success")
    fb_count  = len(results) - ok_count

    print(f"\n  Saved -> {OUTPUT_FILE}")
    print(f"  Sheets : _Summary + {len(results)} quarterly tabs")
    print(f"  OK     : {ok_count}    Fallback : {fb_count}")
    print(f"\n  Power BI tip: Get Data > Excel Workbook > select this file")
    print(f"  Each sheet has a 'Period' column (e.g. Q4-2024) for easy filtering.")
    print(sep)


if __name__ == "__main__":
    main()
