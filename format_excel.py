import yfinance as yf
import pandas as pd
import format_excel

print(yf.__version__)

df = pd.read_csv(r"D:\Agenitc AI\Ticker\Listed_Indian_NBFCs.csv")

fields = {
    "Market Cap": "marketCap",
    "Enterprise Value": "enterpriseValue",
    "Current Price": "currentPrice",
    "P/E": "trailingPE",
    "Forward P/E": "forwardPE",
    "P/B": "priceToBook",
    "EPS": "trailingEps",
    "Book Value": "bookValue",
    "ROE": "returnOnEquity",
    "ROA": "returnOnAssets",
    "Revenue Growth": "revenueGrowth",
    "Earnings Growth": "earningsGrowth",
    "Debt to Equity": "debtToEquity",
    "Dividend Yield": "dividendYield",
    "52 Week High": "fiftyTwoWeekHigh",
    "52 Week Low": "fiftyTwoWeekLow",
    "Industry": "industry",
    "Sector": "sector",
    "Website": "website",
    "Business Summary": "longBusinessSummary",
}


def fetch_info(ticker):
    """Fetch .info once per ticker. Returns None if unavailable."""
    if ticker.strip().lower() == "needs verification":
        return None
    try:
        return yf.Ticker(ticker).info
    except Exception as e:
        # FIX: no more bare `except: pass` — print exactly which ticker
        # failed and why, so a bad ticker doesn't look identical to a
        # network/rate-limit issue.
        print(f"⚠ Could not fetch data for {ticker}: {e}")
        return None


# FIX: fetch each ticker's .info exactly once and reuse it for both the
# converted "Master" workbook and the raw "Complete" workbook, instead of
# hitting the yfinance API twice per ticker.
info_cache = {}
for _, row in df.iterrows():
    ticker = str(row["Yahoo Finance Ticker"]).strip()
    if ticker not in info_cache:
        info_cache[ticker] = fetch_info(ticker)


def build_record(row, converted):
    ticker = str(row["Yahoo Finance Ticker"]).strip()
    record = {"Company Name": row["Company Name"], "Yahoo Finance Ticker": ticker}
    info = info_cache.get(ticker)

    if info is None:
        for column in fields:
            record[column] = 0
        return record

    for column, key in fields.items():
        value = info.get(key, 0)
        if value is None:
            value = 0

        if converted:
            # Convert to Crores
            if key in ["marketCap", "enterpriseValue"] and value != 0:
                value = round(value / 1e7, 2)

            # Convert ratios to %
            if key in [
                "returnOnEquity",
                "returnOnAssets",
                "revenueGrowth",
                "earningsGrowth",
                "dividendYield",
            ] and value != 0:
                value = round(value * 100, 2)

        if isinstance(value, float):
            value = round(value, 2)

        if converted and column == "Market Cap":
            record["Market Cap (₹ Cr)"] = value
        elif converted and column == "Enterprise Value":
            record["Enterprise Value (₹ Cr)"] = value
        else:
            record[column] = value

    return record


# ---------------- Master Data workbook (converted values, 2 sheets) ---------------- #

rows_master = [build_record(row, converted=True) for _, row in df.iterrows()]
master_df = pd.DataFrame(rows_master)

metrics_columns = [
    "Company Name",
    "Yahoo Finance Ticker",
    "Market Cap (₹ Cr)",
    "Enterprise Value (₹ Cr)",
    "Current Price",
    "P/E",
    "Forward P/E",
    "P/B",
    "EPS",
    "Book Value",
    "ROE",
    "ROA",
    "Revenue Growth",
    "Earnings Growth",
    "Debt to Equity",
    "Dividend Yield",
    "52 Week High",
    "52 Week Low",
    "Industry",
    "Sector",
    "Website",
]

profile_columns = [
    "Company Name",
    "Yahoo Finance Ticker",
    "Business Summary",
]

with pd.ExcelWriter("NBFC_Master_Data.xlsx", engine="openpyxl") as writer:
    master_df[metrics_columns].to_excel(writer, sheet_name="NBFC Metrics", index=False)
    master_df[profile_columns].to_excel(writer, sheet_name="Company Profiles", index=False)

format_excel.format_workbook(
    "NBFC_Master_Data.xlsx",
    sheet_name="NBFC Metrics",
    wrap_column=None,
    table_name="NBFCMetrics",
)

format_excel.format_workbook(
    "NBFC_Master_Data.xlsx",
    sheet_name="Company Profiles",
    wrap_column="Business Summary",
    table_name="NBFCProfiles",
)

# ---------------- Complete Data workbook (raw, unconverted, single sheet) ---------------- #

rows_complete = [build_record(row, converted=False) for _, row in df.iterrows()]
complete_df = pd.DataFrame(rows_complete)

# FIX: this .to_excel() call was missing entirely in the original script —
# format_workbook("NBFC_Complete_Data.xlsx") was being called on a file
# that had never been written, which raises FileNotFoundError.
complete_df.to_excel("NBFC_Complete_Data.xlsx", index=False)

format_excel.format_workbook(
    "NBFC_Complete_Data.xlsx",
    wrap_column="Business Summary",
    table_name="NBFCCompleteData",
)
# from openpyxl import load_workbook
# from openpyxl.styles import Font, PatternFill, Alignment
# from openpyxl.worksheet.table import Table, TableStyleInfo


# def format_workbook(
#     excel_file,
#     sheet_name=None,
#     wrap_column="Business Summary",
#     table_name="DataTable",
# ):

#     wb = load_workbook(excel_file)

#     ws = wb[sheet_name] if sheet_name else wb.active

#     # ---------------- Worksheet ---------------- #

#     ws.freeze_panes = "A2"
#     ws.sheet_view.showGridLines = False
#     ws.auto_filter.ref = ws.dimensions

#     # ---------------- Header ---------------- #

#     header_fill = PatternFill(
#         fill_type="solid",
#         fgColor="1F4E78"
#     )

#     header_font = Font(
#         bold=True,
#         color="FFFFFF"
#     )

#     for cell in ws[1]:
#         cell.fill = header_fill
#         cell.font = header_font
#         cell.alignment = Alignment(
#             horizontal="center",
#             vertical="center"
#         )

#     # ---------------- Column Widths ---------------- #

#     if ws.title == "NBFC Metrics":

#         column_widths = {
#             "A": 35,
#             "B": 22,
#             "C": 18,
#             "D": 18,
#             "E": 12,
#             "F": 10,
#             "G": 12,
#             "H": 10,
#             "I": 12,
#             "J": 12,
#             "K": 10,
#             "L": 10,
#             "M": 15,
#             "N": 15,
#             "O": 15,
#             "P": 15,
#             "Q": 15,
#             "R": 15,
#             "S": 22,
#             "T": 22,
#             "U": 35
#         }

#     else:  # Company Profiles sheet

#         column_widths = {
#             "A": 35,   # Company Name
#             "B": 22,   # Yahoo Finance Ticker
#             "C": 80    # Business Summary
#         }

#     for col, width in column_widths.items():
#         ws.column_dimensions[col].width = width

#     # ---------------- Wrap Business Summary ---------------- #

#     summary_col = None

#     if wrap_column is not None:
#         for cell in ws[1]:
#             if cell.value == wrap_column:
#                 summary_col = cell.column
#                 break
            
#     if summary_col is not None:

#         for row in ws.iter_rows(min_row=2):

#             row[summary_col - 1].alignment = Alignment(
#                 wrap_text=True,
#                 vertical="top"
#             )

#     # ---------------- Center Numeric Columns ---------------- #

#     for row in ws.iter_rows(min_row=2):

#         for cell in row[2:18]:
#             cell.alignment = Alignment(
#                 horizontal="center",
#                 vertical="center"
#             )

#     # ---------------- Excel Table ---------------- #

#     if len(ws.tables) == 0:

#         table = Table(
#             displayName=table_name,
#             ref=ws.dimensions
#         )

#         style = TableStyleInfo(
#             name="TableStyleMedium2",
#             showFirstColumn=False,
#             showLastColumn=False,
#             showRowStripes=True,
#             showColumnStripes=False
#         )

#         table.tableStyleInfo = style
#         ws.add_table(table)

#     wb.save(excel_file)

#     print(f"✓ {excel_file} formatted successfully.")