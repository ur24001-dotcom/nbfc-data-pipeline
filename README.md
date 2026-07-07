# nbfc-data-pipeline
Automates the extraction of key financial metrics, company information, and valuation data for Indian NBFCs using the Yahoo Finance API.
---------------------------------------------------------------------------------------------------------------------------------------------------------------

A Python-based data pipeline for automating the collection, processing, and reporting of market data, valuation metrics, and company profiles for listed Indian Non-Banking Financial Companies (NBFCs) using Yahoo Finance.

## Features

- Fetches financial and valuation data using `yfinance`
- Generates a structured Excel workbook with multiple sheets
- Formats Excel output for improved readability
- Handles invalid or unavailable tickers gracefully
- Modular design for easy extension and maintenance

## Data Collected

The pipeline extracts the following information for each NBFC:

- Company Name
- Yahoo Finance Ticker
- Market Capitalization (₹ Cr)
- Enterprise Value (₹ Cr)
- Current Price
- P/E Ratio
- Forward P/E
- Price-to-Book (P/B)
- Earnings Per Share (EPS)
- Book Value
- Return on Equity (ROE)
- Return on Assets (ROA)
- Revenue Growth
- Earnings Growth
- Debt-to-Equity Ratio
- Dividend Yield
- 52 Week High
- 52 Week Low
- Industry
- Sector
- Website
- Business Summary

## Output

The pipeline generates a formatted Excel workbook containing:

### NBFC Metrics

A summary sheet containing valuation and financial metrics for quick comparison.

### Company Profiles

A separate sheet containing company descriptions and business summaries.

## Project Structure

```text
nbfc-data-pipeline/
│
├── data/
│   └── Listed_Indian_NBFCs.csv
│
├── output/
│   └── NBFC_Master_Data.xlsx
│
├── fetch_data.py
├── format_excel.py
├── requirements.txt
├── README.md
└── .gitignore
```

## Installation

Clone the repository:

```bash
git clone https://github.com/<your-username>/nbfc-data-pipeline.git
cd nbfc-data-pipeline
```

Install dependencies:

```bash
pip install -r requirements.txt
```

## Dependencies

- Python 3.10+
- pandas
- yfinance
- openpyxl

Install manually if required:

```bash
pip install pandas yfinance openpyxl
```

## Usage

1. Place the list of NBFCs (including Yahoo Finance tickers) inside the `data` directory.
2. Update the CSV path in `fetch_data.py` if necessary.
3. Run the pipeline:

```bash
python fetch_data.py
```

The formatted Excel workbook will be generated automatically.

## Error Handling

The pipeline:

- Skips placeholder tickers such as `Needs Verification`
- Replaces unavailable values with default values
- Continues execution even if individual tickers fail
- Handles Yahoo Finance API inconsistencies gracefully

## Future Enhancements

- Support for additional financial institutions (Banks, Insurance, AMC, HFCs)
- Historical financial data collection
- Financial statement extraction
- Peer comparison dashboards
- Automated report generation
- Integration with alternative financial data providers

## Disclaimer

This project relies on publicly available Yahoo Finance data through the `yfinance` library. Data availability and accuracy depend on Yahoo Finance and may vary over time.

## License

This project is released under the MIT License.
