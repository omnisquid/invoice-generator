# Invoice Generator

A Python script that turns a week of logged jobs in a spreadsheet into a clean, one-page PDF invoice. It reads the hours, mileage, and extra charges, adds up the totals, and lays everything out with your own business details and logo.

![Sample invoice](sample_invoice.png)

## Why I built it

I used to do every invoice by hand. After entering my hours, charges, and other info, I had to save the file as a PDF, file it, and email it, every week. Now one script builds the PDF and files it in the right folder, which saves me a lot of time.

## What it does

- Reads jobs, rates, and charges from an Excel file
- Adds up mileage, per diem, supplies, priority service, and adjustments
- Shows notes from the spreadsheet next to supplies and adjustments
- Names the PDF with the invoice number and saves it to the folder you choose
- Uses your logo, or your business name if you don't have one

## Built with

- Python
- ReportLab: draws the PDF
- openpyxl: reads the spreadsheet

## Try it

These commands are for Windows PowerShell. The sample data is made up.

```
git clone https://github.com/omnisquid/invoice-generator.git
cd invoice-generator
python -m venv venv
.\venv\Scripts\python.exe -m pip install -r requirements.txt
copy my_details_example.py my_details.py
copy sample_invoice_data.xlsx invoice_data.xlsx
.\venv\Scripts\python.exe make_invoice.py
```

To use your own details and logo, edit `my_details.py`.

## Spreadsheet format

The script reads fixed cells, so start from a copy of `sample_invoice_data.xlsx`
and replace the values. Keep the tab name `SLP Invoice`.

| Cell | What goes there |
|---|---|
| I38 | Invoice date |
| I39 | Invoice number |
| C34 | Priority service fee |
| F34 | Rate per mile |
| H34 | Per diem rate |
| G22 | Total hours |
| G24 | Billable miles |
| F64 | Per diem days |
| F66 | Number of priority services |
| G65, I65 | Supplies note and amount |
| G67, I67 | Adjustments note and amount |

Jobs go in rows 48 to 60, one per row:

| Column | What goes there |
|---|---|
| B | Dates |
| C | Location (a row without one is skipped) |
| D | Scope of work |
| H | Job code |
| I | Price |

The script adds up the subtotals and balance due itself.

## What I learned

Mostly, I learned Python by building something I use every week. What surprised me is how much a script can do on my own computer, including opening files, reading a spreadsheet, and saving the finished invoice in the right folder.
