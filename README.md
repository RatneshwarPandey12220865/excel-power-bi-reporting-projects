# Excel and Power BI reporting projects

| Project | What it shows | Open first |
|---|---|---|
| 1. Excel to Power BI migration | Star schema, DAX, reconciliation, data mapping | `1-excel-to-powerbi-migration/powerbi/SalesMigration.pbip` |
| 2. Automated monthly reporting | Power Query, pivot tables, VBA, PDF export | `2-automated-monthly-reporting/Monthly_Report.xlsm` |
| 3. Multi-source dashboard | PostgreSQL, CSV and Excel in one model, with quality checks | `3-multi-source-dashboard/powerbi/OlistDashboard.pbip` |

Projects 1 and 3 need Power BI Desktop. Project 3 also needs PostgreSQL.

## 1. Excel to Power BI migration

A monthly sales report built in Excel, then rebuilt in Power BI. Data: Microsoft AdventureWorks Sales sample, July 2017 to 15 June 2020, 121,253 order lines.

- `excel/Monthly_Sales_Report.xlsx`: the old report, built on one flat data sheet with SUMIFS formulas.
- `powerbi/SalesMigration.pbip`: the new report. One Sales table is linked to Date, Product and Region. Measures cover total sales, month-on-month growth and year to date.
- `excel/Reconciliation.xlsx`: old totals against new ones by month, category and region. Total sales are $109,809,274.20 in both, and all 78 detail rows match.
- `docs/Data_Mapping.docx`: where each field and figure comes from.

The new totals in `Reconciliation.xlsx` are DAX measures running in Excel's data model, with the same tables and measures as the Power BI file. The Power BI report has its own Reconciliation page too.

## 2. Automated monthly reporting

Combines the monthly CSV files in `input`, cleans them, and refreshes the pivot tables and charts. Data: AdventureWorks reseller sales, July 2019 to June 2020, 30,726 order lines.

To run it, open `Monthly_Report.xlsm`, enable macros and click **Refresh and export PDF**. The PDF goes to `output`. For a new month, add its CSV to `input` and click again.

- The CSV files were made for this project from the AdventureWorks data, with common errors added on purpose: 301 duplicate rows, 60 blank categories, untidy region names, mixed header styles and amounts stored as text.
- Each file ends with a control total. If the cleaned data does not match it, the File Check sheet shows which file is wrong and no PDF is made.
- The macro code is also in `vba/MonthlyReport.bas`.

## 3. Multi-source dashboard with quality checks

Data: the Olist Brazilian e-commerce dataset, from Olist's own GitHub copy (`olist/work-at-olist-data`).

| Source | Tables |
|---|---|
| PostgreSQL | Orders, order items, customers |
| CSV | Payments, products |
| Excel | Sellers, category names in English, Brazilian states |

Set up the database first. In PowerShell, from this folder:

    powershell -ExecutionPolicy Bypass -File .\3-multi-source-dashboard\sql\load_postgres.ps1

It asks for your PostgreSQL password, then creates and fills a database called `olist`. Next, open the `.pbip` file and click **Refresh**. Power BI asks for the same PostgreSQL login.

What the quality checks find:

| Check | Issues |
|---|---|
| Duplicate keys | 0 |
| Blank keys | 0 |
| Delivered orders with no delivery date | 8 |
| Products with no category | 610 |
| Products whose category has no English name | 13 |
| Orders with no items | 775 |
| Orders with no payment | 1 |
| Order items whose product is not in the product file | 0 |
| Orders where payments differ from items plus freight by more than R$ 0.05 | 323 |

## Opening the Power BI files

1. If the project is not in the folder it was built in, go to **Transform data > Edit parameters** and set `ProjectFolder` to your own path, ending with a backslash: the `1-excel-to-powerbi-migration` folder for Project 1, or `3-multi-source-dashboard` for Project 3.
2. The files hold no data, so visuals are blank at first. Click **Refresh now** in the bar above the report. If the bar comes back, click it again: the first refresh links the tables and the second loads the data. Loading can take a couple of minutes. If a bar about pending changes appears afterwards, click **Apply changes**.

Project 2 finds its own folder, so it needs no change.

## Data credits

- AdventureWorks Sales sample: Microsoft, `microsoft/powerbi-desktop-samples`.
- Brazilian E-Commerce Public Dataset: Olist. Kaggle lists it under CC BY-NC-SA 4.0, so it is for non-commercial use.
