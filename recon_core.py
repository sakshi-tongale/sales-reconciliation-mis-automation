"""Data validation, reconciliation and MIS aggregation logic."""
from datetime import date

import pandas as pd

TOL = 0.01  # rupee tolerance when comparing amounts
ISSUE_COLS = ["issue_type", "order_id", "severity", "details", "suggested_action"]

SALES_REQUIRED = ["order_id", "order_date", "customer", "region", "product", "quantity",
                  "unit_price", "amount", "status", "salesperson"]
FINANCE_REQUIRED = ["order_id", "posting_date", "customer", "amount_booked", "payment_status"]


def check_columns(df: pd.DataFrame, required: list, label: str) -> None:
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"{label} is missing required column(s): {', '.join(missing)}")


def prepare_sales(sales: pd.DataFrame) -> pd.DataFrame:
    s = sales.copy()
    s["_date"] = pd.to_datetime(s["order_date"], errors="coerce")
    for c in ["quantity", "unit_price", "amount"]:
        s[c] = pd.to_numeric(s[c], errors="coerce")
    return s


def quality_checks(sales: pd.DataFrame) -> pd.DataFrame:
    """Row-level data quality checks on the sales extract."""
    s = prepare_sales(sales)
    today = pd.Timestamp(date.today())
    issues = []

    def add(mask, issue_type, severity, detail, action):
        for _, r in s[mask].iterrows():
            issues.append(dict(issue_type=issue_type, order_id=r.order_id, severity=severity,
                               details=detail(r), suggested_action=action))

    add(s.duplicated("order_id", keep="first"), "Duplicate order", "High",
        lambda r: f"{r.order_id} appears more than once", "Confirm with Sales Ops and remove the duplicate row")
    for col in ["customer", "region", "product", "salesperson"]:
        blank = s[col].isna() | (s[col].astype(str).str.strip() == "")
        add(blank, f"Missing {col}", "Medium", lambda r, c=col: f"{c} is blank for {r.order_id}",
            f"Fill {col} from the source system")
    add(s["_date"].isna(), "Invalid date", "High",
        lambda r: f"order_date '{r.order_date}' cannot be read as a date", "Correct the date at source")
    add(s["_date"] > today, "Future-dated order", "Medium",
        lambda r: f"order_date {r.order_date} is in the future", "Verify the date with the sales owner")
    add((s["quantity"] <= 0) | (s["unit_price"] <= 0), "Non-positive quantity or price", "High",
        lambda r: f"quantity={r.quantity}, unit_price={r.unit_price}", "Check for a return or an entry error")
    calc = (s["quantity"] * s["unit_price"]).round(2)
    add((s["amount"] - calc).abs() > TOL, "Amount does not equal qty x price", "High",
        lambda r: f"amount {r.amount:,.2f} vs qty x price {r.quantity * r.unit_price:,.2f}",
        "Recalculate the amount and correct the invoice or record")
    return pd.DataFrame(issues, columns=ISSUE_COLS)


def reconcile(sales: pd.DataFrame, finance: pd.DataFrame) -> pd.DataFrame:
    """Order-level reconciliation of the sales system against the finance ledger."""
    sd = (sales.drop_duplicates("order_id", keep="first")[["order_id", "customer", "amount"]]
          .rename(columns={"amount": "sales_amount"}))
    sd["sales_amount"] = pd.to_numeric(sd["sales_amount"], errors="coerce")
    fd = (finance.drop_duplicates("order_id", keep="first")[["order_id", "amount_booked", "payment_status"]])
    fd["amount_booked"] = pd.to_numeric(fd["amount_booked"], errors="coerce")
    m = sd.merge(fd, on="order_id", how="outer", indicator=True)
    m["difference"] = (m["sales_amount"].fillna(0) - m["amount_booked"].fillna(0)).round(2)

    def status(r):
        if r["_merge"] == "left_only":
            return "Missing in Finance"
        if r["_merge"] == "right_only":
            return "Missing in Sales"
        return "Amount Mismatch" if abs(r["difference"]) > TOL else "Matched"

    m["status"] = m.apply(status, axis=1)
    m = m.drop(columns="_merge")[["order_id", "sales_amount", "amount_booked", "difference", "status",
                                  "customer", "payment_status"]]
    order = {"Amount Mismatch": 0, "Missing in Finance": 1, "Missing in Sales": 2, "Matched": 3}
    return m.sort_values(by=["status", "order_id"], key=lambda c: c.map(order) if c.name == "status" else c
                         ).reset_index(drop=True)


def recon_exceptions(recon: pd.DataFrame) -> pd.DataFrame:
    issues = []
    for _, r in recon[recon.status != "Matched"].iterrows():
        if r.status == "Amount Mismatch":
            d = f"Sales {r.sales_amount:,.2f} vs Finance {r.amount_booked:,.2f} (difference {r.difference:,.2f})"
            a, sev = "Review invoice vs ledger posting and book an adjustment", "High"
        elif r.status == "Missing in Finance":
            d = f"Order of {r.sales_amount:,.2f} exists in Sales but is not booked in Finance"
            a, sev = "Ask Finance to book the revenue or confirm the order is cancelled", "High"
        else:
            d = f"Ledger entry of {r.amount_booked:,.2f} has no matching sales order"
            a, sev = "Find the source order or reverse the ledger entry", "High"
        issues.append(dict(issue_type=r.status, order_id=r.order_id, severity=sev, details=d,
                           suggested_action=a))
    return pd.DataFrame(issues, columns=ISSUE_COLS)


def clean_sales(sales: pd.DataFrame) -> pd.DataFrame:
    """Rows safe to use for MIS: de-duplicated, valid date, positive qty and price."""
    s = prepare_sales(sales).drop_duplicates("order_id", keep="first")
    s = s[s["_date"].notna() & (s["_date"] <= pd.Timestamp(date.today()))
          & (s["quantity"] > 0) & (s["unit_price"] > 0) & s["amount"].notna()].copy()
    s["order_date"] = s["_date"].dt.strftime("%Y-%m-%d")
    s["month"] = s["_date"].dt.strftime("%Y-%m")
    for c in ["customer", "region", "product"]:
        s[c] = s[c].fillna("").astype(str).str.strip().replace("", "Unassigned")
    return s[["order_id", "order_date", "month", "customer", "region", "product", "quantity",
              "unit_price", "amount"]].reset_index(drop=True)


def run_all(sales: pd.DataFrame, finance: pd.DataFrame) -> dict:
    check_columns(sales, SALES_REQUIRED, "Sales file")
    check_columns(finance, FINANCE_REQUIRED, "Finance file")
    qc = quality_checks(sales)
    recon = reconcile(sales, finance)
    exceptions = pd.concat([qc, recon_exceptions(recon)], ignore_index=True)
    sev = {"High": 0, "Medium": 1, "Low": 2}
    exceptions = exceptions.sort_values(by=["severity", "issue_type", "order_id"],
                                        key=lambda c: c.map(sev) if c.name == "severity" else c
                                        ).reset_index(drop=True)
    return dict(clean=clean_sales(sales), recon=recon, exceptions=exceptions,
                raw_rows=len(sales), raw_finance_rows=len(finance))
