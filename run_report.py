"""Command-line runner.
  python run_report.py                                  -> uses data/sales_system.csv + data/finance_ledger.csv
  python run_report.py my_sales.csv my_finance.csv      -> uses your own files
Output: outputs/MIS_Reconciliation_Report.xlsx
"""
import sys
from pathlib import Path

import pandas as pd

import recon_core as core
from report import build_report

ROOT = Path(__file__).parent
sales_path = Path(sys.argv[1]) if len(sys.argv) > 2 else ROOT / "data" / "sales_system.csv"
fin_path = Path(sys.argv[2]) if len(sys.argv) > 2 else ROOT / "data" / "finance_ledger.csv"
out = ROOT / "outputs" / "MIS_Reconciliation_Report.xlsx"
out.parent.mkdir(exist_ok=True)

res = core.run_all(pd.read_csv(sales_path), pd.read_csv(fin_path))
build_report(res, out)

recon, exc = res["recon"], res["exceptions"]
print(f"Sales rows read      : {res['raw_rows']}")
print(f"Orders reconciled    : {len(recon)}  (matched: {(recon.status == 'Matched').sum()})")
print(f"Exceptions found     : {len(exc)}  (high: {(exc.severity == 'High').sum()})")
print(exc.issue_type.value_counts().to_string())
print(f"\nReport saved to {out}")
