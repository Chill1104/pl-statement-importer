# pl-statement-importer

Python tool that unzips financial statement files, builds an Excel P&L template for each company, and imports quarterly and yearly data into it automatically.

Built to replace manual copy-and-paste when collecting public company financials (SET-listed companies, Thai-language statements) for analysis.

<img width="1492" height="661" alt="image" src="https://github.com/user-attachments/assets/1785b461-bc8f-4b67-92fb-6c13957ea897" />
<img width="1483" height="658" alt="image" src="https://github.com/user-attachments/assets/e07d5584-0ac9-4e62-b188-56e2ada06a2f" />

## Requirements

- Python 3
- openpyxl (`pip install openpyxl`)

## How to use

1. **`unzip_files.py`**: Finds all .zip files in a folder (including subfolders), asks for confirmation, extracts them, and can delete the ZIPs afterwards.
2. **`make_template.py`**: Creates a company sheet in an Excel workbook with a P&L layout: Q1-Q4, Yearly, % Common Size, % YoY Growth. Can also extend an existing sheet with new years.
3. **`import_data.py`**: Reads the source .xlsx statements, finds the P&L sheet, detects the unit and period, and writes each line item into the template.

## How to get the Excel files

1. Go to the SET website (Stock Exchange of Thailand): https://www.set.or.th
2. Search for the stock you want to analyze.
3. Open the **ข่าว** (News) tab, scroll down to **ข่าวงบการเงิน** (Financial Statement News), and download all the statements.
4. Put all the downloaded files into one folder.
5. Run `unzip_files.py` and select that folder.

## Template features

- One sheet per company, one column per year (from 2010)
- 16 line items: Sales Revenue, Other Income, Total Revenue, Gross Profit, Cost of Sales, Selling Expenses, Administrative Expenses, Total Expenses, EBIT, Finance Costs, EBT, Income Tax, Net Profit, Other Comprehensive Income, Total Comprehensive Income, EPS
- Numbers shown in million baht (stored in full baht)
- Green / red font when a value is higher / lower than the previous year

## Import features

- Detects the P&L sheet automatically
- Detects the unit (baht, thousand baht, million baht) and converts to baht
- Detects the reporting period (Q1, Q2, Q3, or full year) and converts Buddhist Era years to C.E.
- Never overwrites existing values; prints a warning when new data conflicts
- Calculates Q4 as Yearly - Q1 - Q2 - Q3
- Calculates % Common Size (against Sales Revenue) and % YoY Growth with Excel formulas

## Assumptions

- Statements are Thai-language SET-style Excel files (.xlsx)
- Calendar fiscal year (quarters end in March, June, September, December)
- Only the income statement (P&L) is imported

## Known limitations and next steps

- Row numbers for line items are hard-coded and shared between scripts
- Line items are matched by Thai keywords, which can miss unusual labels
- Formulas written by openpyxl have no stored values until the file is opened and saved in Excel (pandas shows NaN before that)
- No sanity checks yet
- Balance sheet and cash flow are not supported

## Data accuracy

The script matches line items by their Thai wording (for example, the name of the net profit line). Companies sometimes use different or unusual wording, so some values may be missing, put in the wrong row, or wrongly matched. Always check the imported numbers against the original financial statements before using them for analysis.
