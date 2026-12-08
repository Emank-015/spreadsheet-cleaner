# Spreadsheet Cleaner & Report Generator

Turns a messy sales/orders spreadsheet into a clean, formatted Excel report in seconds.
A cleanup that normally takes hours is one command.

## What it fixes

- Removes duplicate rows (including ones hidden by different spacing/casing)
- Standardizes inconsistent date formats (`03/04/2025`, `4 Mar 2025`, `March 4, 2025`)
- Fixes text casing and extra spaces
- Converts prices stored as text (`$1,200.50`, `24.99 USD`) into real numbers
- Handles missing values: unusable rows are set aside for review, never silently deleted

## What you get

An Excel report with three sheets:

| Sheet | Contents |
|---|---|
| **Summary** | Revenue totals, totals by product and by month, top 5 products, count of problems fixed |
| **Clean Data** | The cleaned, formatted rows |
| **Rejected Rows** | Rows that couldn't be fixed, with the original Excel row number and the reason |

![Report summary](images/summary.png)

## Try it

```
pip install -r requirements.txt
python clean.py examples/messy_orders.xlsx
```

Options:

```
python clean.py file.csv -o report.xlsx    # CSV input, custom output name
python clean.py file.xlsx --dayfirst       # read 03/04/2025 as 3 April
```

See the included `examples/` folder for a messy input file and the finished report.

## Need this for your own spreadsheets?

I clean and report on messy order/sales data for small businesses.
Send me your file and get a clean report back, usually the same day.

Contact: emankhaaan15@gmail.com