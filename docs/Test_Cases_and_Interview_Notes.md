# Test cases

The sample data has these issues injected on purpose, so you can verify each check.

| ID | Check | Injected in sample | Expected exceptions | Pass/Fail |
|---|---|---|---|---|
| T1 | Duplicate order | 8 duplicated rows | 8 "Duplicate order" | |
| T2 | Missing region | 10 blanks | 10 "Missing region" | |
| T3 | Missing customer | 5 blanks | 5 "Missing customer" | |
| T4 | Invalid date | 5 bad strings | 5 "Invalid date" | |
| T5 | Future-dated | 5 future dates | 5 "Future-dated order" | |
| T6 | Negative quantity | 4 rows | 4 "Non-positive quantity or price" | |
| T7 | Missing in Finance | 15 orders dropped from ledger | 15 | |
| T8 | Missing in Sales | 7 ledger-only orders | 7 | |
| T9 | Amount mismatch | 20 ledger amounts changed, 6 sales amounts changed | about 25 (some rows overlap) | |
| T10 | Excel formulas | Open the report in Excel | No #REF!, #NAME? or #VALUE! errors | |
| T11 | Tolerance | Change Summary!B3 to 5000 | Matched count rises, status column updates | |
| T12 | Wrong file | Upload a CSV with missing columns | Friendly error naming the missing columns | |

Run `python run_report.py` and compare the printed counts with the table.

# Interview notes

**Pitch (30 seconds):** "I automated a month-end task that analysts usually do by hand. It validates a sales extract,
reconciles it against the finance ledger, logs every exception with a suggested action, and produces an Excel MIS
report with live formulas and charts. I used simulated data with deliberately injected errors so I could test that each
check catches what it should."

**Likely questions**
- *Why keep the first duplicate?* Assumption: the first record is the original. In a real project I would confirm with Sales Ops.
- *Why a tolerance?* Rounding differences are normal; the tolerance is an editable input so the business can set it.
- *Why formulas instead of hardcoded values?* Reviewers and auditors can trace numbers, and the report updates when inputs change.
- *What would you add next?* Scheduled runs, an email of the exceptions to owners, and a Power BI dashboard on the same output.
- *How is this relevant to a BA role?* Requirements for data quality, exception handling and reporting are the core of MIS work;
  the Owner and Status columns support a resolution workflow.

**Resume bullet ideas**
- Built a Python tool that validates a sales extract and reconciles it against a finance ledger, flagging 8 types of
  data-quality and reconciliation exceptions with severity and suggested actions (simulated data).
- Automated generation of an Excel MIS report with about 1,100 live formulas, conditional formatting and charts,
  reducing a manual month-end process to one command.
- Designed an exception log with Owner and Status tracking to support resolution and audit review.
