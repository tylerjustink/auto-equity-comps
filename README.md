# auto-equity-comps

A Python tool that pulls market data for a watchlist of Canadian and U.S. stocks and builds a comparable company analysis in Excel, formatted like an investment banking comps sheet.

## Overview

The workbook puts Canadian financial institutions and North American consumer and retail companies side by side. Market data and financials come from Yahoo Finance through `yfinance`, and `openpyxl` writes and formats the Excel file.

## Company coverage

| Financial Institutions | Consumer & Retail |
| :--- | :--- |
| Royal Bank of Canada (RY.TO) | Dollarama (DOL.TO) |
| TD Bank (TD.TO) | Aritzia (ATZ.TO) |
| Bank of Montreal (BMO.TO) | Alimentation Couche-Tard (ATD.TO) |
| Scotiabank (BNS.TO) | Loblaw (L.TO) |
| CIBC (CM.TO) | Restaurant Brands International (QSR.TO) |
| National Bank (NA.TO) | Lululemon (LULU) |
| Manulife (MFC.TO) | Costco (COST) |
| Sun Life (SLF.TO) | TJX Companies (TJX) |
| Intact Financial (IFC.TO) | |

## Workbook structure

The script writes an Excel workbook, which has two sheets:

| Financial Metric | FIG_Comps | Consumer_Comps |
| :--- | :---: | :---: |
| Share Price | Yes | Yes |
| Market Capitalization | Yes | Yes |
| Enterprise Value | | Yes |
| Trailing P/E | Yes | Yes |
| Forward P/E | Yes | Yes |
| P/B | Yes | |
| EV/EBITDA | | Yes |
| Return on Equity | Yes | |
| Dividend Yield | Yes | |
| Gross Margin | | Yes |

## Methodology

- Market cap and enterprise value are in CAD billions.
- Share prices stay in their trading currency.
- Mean and median rows are calculated with Excel formulas.
- Share prices are left out of the summary statistics.
- Missing data shows as `N/A`.
- Multiples that aren't meaningful show as `NM`.
- Formatting follows standard investment banking conventions.

## Repository contents

| File | What it does |
| :--- | :--- |
| `comps_tracker.py` | Pulls the data and builds the workbook |
| `validate_comps.py` | Validates the generated workbook |
| `refresh_tracker.bat` | Reruns the tracker on Windows with a double-click |

## Getting started

### Prerequisites

- Python 3
- An internet connection
- Microsoft Excel or another spreadsheet app

### Installation

```bash
python -m pip install yfinance openpyxl
```

### Usage

Run the tracker from the repository root:

```bash
python comps_tracker.py
```

The workbook is saved in the same folder as the script. To refresh the data on Windows, double-click `refresh_tracker.bat` instead of using the command line.

To check the output, run the validator:

```bash
python validate_comps.py
```

## Data limitations

Yahoo Finance data can be delayed, incomplete, or inconsistent between tickers. Fundamentals and analyst estimates update on a different schedule from prices.

This project is for learning and first-pass screening. It doesn't replace verified financial statements or institutional data, and it isn't investment advice.

## Author

Tyler Kendall  
Honours Bachelor of Commerce, Finance  
Telfer School of Management, University of Ottawa
