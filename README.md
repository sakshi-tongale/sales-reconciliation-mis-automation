# Sales vs Finance Reconciliation & MIS Automation

> **Case study project.** All data is simulated. Built to demonstrate data validation, reconciliation,
> MIS reporting and Excel automation skills.

## The problem
Every month-end, an analyst manually compares the sales system export with the finance ledger in Excel,
hunts for duplicates and missing values, and builds MIS charts by hand. It takes hours and errors slip through.

## The solution
Upload two files (or run the CLI) and the tool will:
1. **Validate** the sales extract (duplicates, missing fields, invalid or future dates, bad quantities, wrong amounts)
2. **Reconcile** sales vs finance order by order (Matched / Amount Mismatch / Missing in Finance / Missing in Sales)
3. **Log exceptions** with severity and a suggested action, plus Owner and Status columns for tracking
4. **Build an Excel MIS report** with live formulas and charts: monthly revenue, revenue by region, top customers

A ready-made sample output is in `outputs/MIS_Reconciliation_Report.xlsx`.

## Screenshots
<!-- Save screenshots in /screenshots and uncomment: -->
<!-- ![Exceptions](screenshots/exceptions.png) -->
<!-- ![Excel report](screenshots/excel-summary.png) -->

## Run it
```bash
pip install -r requirements.txt
python generate_data.py          # creates sample sales + finance files in /data
streamlit run app.py             # web app at http://localhost:8501
python run_report.py             # or: build the Excel report from the command line
```
If `streamlit` is not recognised, use `python -m streamlit run app.py`.

### Use your own files
`python run_report.py my_sales.csv my_finance.csv`, or upload them in the app.
Required columns:
- **Sales:** order_id, order_date, customer, region, product, quantity, unit_price, amount, status, salesperson
- **Finance:** order_id, posting_date, customer, amount_booked, payment_status

## Validation and reconciliation rules
| Check | Severity |
|---|---|
| Duplicate order_id in sales | High |
| Invalid date (cannot be parsed) | High |
| Quantity or unit price <= 0 | High |
| Amount != quantity x unit price | High |
| Amount mismatch between Sales and Finance (tolerance in Summary!B3) | High |
| Order in Sales but not in Finance, or the reverse | High |
| Missing customer / region / product / salesperson | Medium |
| Future-dated order | Medium |

## Excel report sheets
Summary, Monthly_Revenue, By_Region, Top_Customers, Reconciliation, Exceptions, Sales_Clean, Notes.
Totals, counts, differences and statuses are formulas (about 1,100 in the sample), so the workbook recalculates
if you edit data or the tolerance. Opening in Excel recalculates automatically.

## Project structure
| File | Purpose |
|---|---|
| `recon_core.py` | Validation, reconciliation and cleaning logic |
| `report.py` | Excel report builder (openpyxl) |
| `app.py` | Streamlit web app |
| `run_report.py` | Command-line runner |
| `generate_data.py` | Sample data with deliberately injected issues |
| `docs/` | Test cases and interview notes |

## Author
Sakshi Tongale | sakshitongale16@gmail.com |
