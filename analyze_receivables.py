"""Measure how late customers pay, and decide who to chase first.

Reads the validated invoice CSV produced by validate_data.py and writes a brand-new Excel workbook with:
  - Input Data         the validated records the analysis was run on
  - Summary            DSO, best-possible DSO, collection effectiveness, overdue cash, cost of late payment
  - DSO Trend          days sales outstanding every 30 days over the history
  - Ageing             open invoices grouped by how far past due they are
  - Customer Profiles  how each customer actually pays, plus open and overdue balances
  - Dunning List       overdue invoices ranked by priority, with the suggested action

Definitions (all measured at the --as-of date):
  - Open invoice        invoice date <= date and (not paid, or paid after that date)
  - DSO                 open receivables / credit sales in the last 90 days * 90
  - Best-possible DSO   *current* (not yet due) receivables / credit sales in the last 90 days * 90
                        (the DSO you would have if nobody were late; the gap is the cash trapped by lateness)
  - CEI                 (opening receivables + credit sales - closing receivables) /
                        (opening receivables + credit sales - closing current receivables) * 100, over the last 90 days
  - Days late           paid date - due date (negative = paid early)
  - Cost of lateness    amount * annual financing rate * days late / 365
  - Priority score      overdue amount * (1 + days overdue / 30)
"""

import argparse
import csv
import os
import statistics
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from receivables_common import CSV_FIELDS, DEFAULT_AS_OF, OUTPUT_WORKBOOK_PATH, VALIDATED_DATA_PATH, Invoice

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
RISK_FILL = PatternFill("solid", fgColor="F8CBAD")
GOOD_FILL = PatternFill("solid", fgColor="C6EFCE")
WARN_FILL = PatternFill("solid", fgColor="FFEB9C")

BUCKETS = ["Not yet due", "1-30 days", "31-60 days", "61-90 days", "Over 90 days"]

DSO_FIELDS = ["date", "credit_sales_90d", "open_receivables", "overdue_receivables", "overdue_pct", "dso_days", "best_possible_dso_days"]
AGEING_FIELDS = ["bucket", "invoices", "amount", "share_pct", "cumulative_pct"]
PROFILE_FIELDS = [
    "customer_id",
    "customer_name",
    "invoices_paid",
    "avg_days_to_pay",
    "avg_days_late",
    "late_share_pct",
    "late_days_std",
    "cost_of_lateness",
    "open_balance",
    "overdue_balance",
    "oldest_days_overdue",
    "behaviour",
]
DUNNING_FIELDS = [
    "priority_rank",
    "invoice_id",
    "customer_name",
    "behaviour",
    "amount",
    "due_date",
    "days_overdue",
    "bucket",
    "priority_score",
    "cumulative_cash_pct",
    "expected_collection_pct",
    "action",
]


class Assumptions:
    """Business assumptions behind the analysis (all overridable from the command line)."""

    def __init__(self, args: argparse.Namespace):
        self.as_of = date.fromisoformat(args.as_of)
        self.financing_rate = args.financing_rate
        self.window = args.dso_window_days
        self.collect_prob = {"1-30 days": 0.97, "31-60 days": 0.90, "61-90 days": 0.75, "Over 90 days": 0.50}


def read_invoices(path: str) -> list[Invoice]:
    with open(path, newline="", encoding="utf-8") as f:
        return [Invoice(**row) for row in csv.DictReader(f)]


def is_open(inv: Invoice, on: date) -> bool:
    return inv.invoice_date <= on and (inv.paid_date is None or inv.paid_date > on)


def bucket_for(days_overdue: int) -> str:
    if days_overdue <= 0:
        return BUCKETS[0]
    if days_overdue <= 30:
        return BUCKETS[1]
    if days_overdue <= 60:
        return BUCKETS[2]
    if days_overdue <= 90:
        return BUCKETS[3]
    return BUCKETS[4]


def sales_in_window(invoices: list[Invoice], end: date, days: int) -> float:
    start = end - timedelta(days=days)
    return sum(i.amount for i in invoices if start < i.invoice_date <= end)


def receivables(invoices: list[Invoice], on: date) -> tuple[float, float, float]:
    """Return (open, overdue, current) receivables at a date."""
    opn = overdue = 0.0
    for i in invoices:
        if is_open(i, on):
            opn += i.amount
            if i.due_date < on:
                overdue += i.amount
    return opn, overdue, opn - overdue


def build_dso_trend(invoices: list[Invoice], a: Assumptions, points: int = 20) -> list[dict]:
    rows = []
    for k in range(points - 1, -1, -1):
        on = a.as_of - timedelta(days=30 * k)
        sales = sales_in_window(invoices, on, a.window)
        if sales <= 0:
            continue
        opn, overdue, current = receivables(invoices, on)
        rows.append(
            {
                "date": on.isoformat(),
                "credit_sales_90d": round(sales),
                "open_receivables": round(opn),
                "overdue_receivables": round(overdue),
                "overdue_pct": round(100 * overdue / opn, 1) if opn else 0.0,
                "dso_days": round(opn / sales * a.window, 1),
                "best_possible_dso_days": round(current / sales * a.window, 1),
            }
        )
    return rows


def build_ageing(invoices: list[Invoice], a: Assumptions) -> list[dict]:
    totals = {b: [0, 0.0] for b in BUCKETS}
    for i in invoices:
        if is_open(i, a.as_of):
            b = bucket_for((a.as_of - i.due_date).days)
            totals[b][0] += 1
            totals[b][1] += i.amount
    grand = sum(v[1] for v in totals.values()) or 1.0
    rows, cum = [], 0.0
    for b in BUCKETS:
        cum += totals[b][1]
        rows.append(
            {
                "bucket": b,
                "invoices": totals[b][0],
                "amount": round(totals[b][1]),
                "share_pct": round(100 * totals[b][1] / grand, 1),
                "cumulative_pct": round(100 * cum / grand, 1),
            }
        )
    return rows


def classify(avg_days_late: float, late_share: float) -> str:
    if avg_days_late <= 3 and late_share < 0.35:
        return "Reliable"
    if avg_days_late <= 20:
        return "Slow"
    return "Chronic"


def build_profiles(invoices: list[Invoice], a: Assumptions) -> list[dict]:
    by_customer: dict[str, list[Invoice]] = {}
    for i in invoices:
        by_customer.setdefault(i.customer_id, []).append(i)

    rows = []
    for cid, group in by_customer.items():
        paid = [i for i in group if i.paid_date is not None and i.paid_date <= a.as_of]
        late_days = [(i.paid_date - i.due_date).days for i in paid]
        avg_late = statistics.mean(late_days) if late_days else 0.0
        late_share = sum(1 for d in late_days if d > 0) / len(late_days) if late_days else 0.0
        cost = sum(i.amount * a.financing_rate * max(0, (i.paid_date - i.due_date).days) / 365 for i in paid)
        open_inv = [i for i in group if is_open(i, a.as_of)]
        overdue = [i for i in open_inv if i.due_date < a.as_of]
        rows.append(
            {
                "customer_id": cid,
                "customer_name": group[0].customer_name,
                "invoices_paid": len(paid),
                "avg_days_to_pay": round(statistics.mean((i.paid_date - i.invoice_date).days for i in paid), 1) if paid else "",
                "avg_days_late": round(avg_late, 1),
                "late_share_pct": round(100 * late_share, 1),
                "late_days_std": round(statistics.pstdev(late_days), 1) if len(late_days) > 1 else 0.0,
                "cost_of_lateness": round(cost),
                "open_balance": round(sum(i.amount for i in open_inv)),
                "overdue_balance": round(sum(i.amount for i in overdue)),
                "oldest_days_overdue": max(((a.as_of - i.due_date).days for i in overdue), default=0),
                "behaviour": classify(avg_late, late_share),
            }
        )
    rows.sort(key=lambda r: -r["overdue_balance"])
    return rows


def build_dunning(invoices: list[Invoice], profiles: list[dict], a: Assumptions) -> list[dict]:
    behaviour = {p["customer_id"]: p["behaviour"] for p in profiles}
    rows = []
    for i in invoices:
        if not is_open(i, a.as_of) or i.due_date >= a.as_of:
            continue
        days = (a.as_of - i.due_date).days
        b = bucket_for(days)
        beh = behaviour[i.customer_id]
        if days > 90:
            action = "Escalate: senior call, hold new orders, agree a payment plan"
        elif days > 30 or beh == "Chronic":
            action = "Phone call today and confirm a payment date"
        else:
            action = "Friendly reminder email with the invoice attached"
        rows.append(
            {
                "invoice_id": i.invoice_id,
                "customer_name": i.customer_name,
                "behaviour": beh,
                "amount": round(i.amount),
                "due_date": i.due_date.isoformat(),
                "days_overdue": days,
                "bucket": b,
                "priority_score": round(i.amount * (1 + days / 30)),
                "expected_collection_pct": round(100 * a.collect_prob[b]),
                "action": action,
            }
        )
    rows.sort(key=lambda r: -r["priority_score"])
    total = sum(r["amount"] for r in rows) or 1.0
    cum = 0.0
    for rank, r in enumerate(rows, start=1):
        cum += r["amount"]
        r["priority_rank"] = rank
        r["cumulative_cash_pct"] = round(100 * cum / total, 1)
    return rows


def build_summary(invoices, trend, ageing, profiles, dunning, a: Assumptions) -> list[tuple[str, object]]:
    opn, overdue, current = receivables(invoices, a.as_of)
    sales = sales_in_window(invoices, a.as_of, a.window)
    dso = opn / sales * a.window
    best = current / sales * a.window
    daily_sales = sales / a.window

    begin_open = receivables(invoices, a.as_of - timedelta(days=a.window))[0]
    denom = begin_open + sales - current
    cei = 100 * (begin_open + sales - opn) / denom if denom else 0.0

    paid_late_cost = sum(p["cost_of_lateness"] for p in profiles)
    overdue_cost = sum(i.amount * a.financing_rate * (a.as_of - i.due_date).days / 365 for i in invoices if is_open(i, a.as_of) and i.due_date < a.as_of)
    top5 = profiles[:5]
    top5_share = 100 * sum(p["overdue_balance"] for p in top5) / overdue if overdue else 0.0
    chronic = [p for p in profiles if p["behaviour"] == "Chronic"]
    n_for_half = next((r["priority_rank"] for r in dunning if r["cumulative_cash_pct"] >= 50), len(dunning))

    return [
        ("As-of date", a.as_of.isoformat()),
        ("Invoices in ledger", len(invoices)),
        ("Customers", len(profiles)),
        ("", ""),
        (f"Credit sales, last {a.window} days", round(sales)),
        ("Open receivables", round(opn)),
        ("   of which overdue", round(overdue)),
        ("   overdue as % of open receivables", round(100 * overdue / opn, 1) if opn else 0.0),
        ("", ""),
        ("DSO (days)", round(dso, 1)),
        ("Best-possible DSO (days): nobody late", round(best, 1)),
        ("Days of sales trapped by lateness", round(dso - best, 1)),
        ("Cash released if every overdue invoice were paid today", round(overdue)),
        (f"Collection effectiveness index, last {a.window} days (%)", round(cei, 1)),
        ("", ""),
        ("Customers classed Chronic", len(chronic)),
        ("Top-5 customers' share of overdue cash (%)", round(top5_share, 1)),
        (f"Overdue invoices to chase to recover half of overdue cash", n_for_half),
        ("", ""),
        ("Financing cost of lateness on invoices already paid", round(paid_late_cost)),
        ("Financing cost accrued so far on invoices still overdue", round(overdue_cost)),
        ("Assumption: annual financing rate", a.financing_rate),
    ]


def autosize_columns(ws) -> None:
    for col_cells in ws.columns:
        length = max((len(str(c.value)) for c in col_cells if c.value is not None), default=10)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(length + 2, 70)


def write_sheet(ws, fieldnames: list[str], rows: list[dict]) -> None:
    ws.append(fieldnames)
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    for row in rows:
        ws.append([row.get(f, "") for f in fieldnames])
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(fieldnames))}{len(rows) + 1}"
    autosize_columns(ws)


def highlight_rows(ws, fieldnames: list[str], column: str, predicate, fill) -> None:
    col = fieldnames.index(column)
    for row_cells in ws.iter_rows(min_row=2, max_row=ws.max_row):
        if predicate(row_cells[col].value):
            for cell in row_cells:
                cell.fill = fill


def build_workbook(input_rows, summary, trend, ageing, profiles, dunning) -> Workbook:
    wb = Workbook()

    ws_input = wb.active
    ws_input.title = "Input Data"
    write_sheet(ws_input, CSV_FIELDS, input_rows)

    ws_sum = wb.create_sheet("Summary")
    ws_sum.append(["Metric", "Value"])
    for cell in ws_sum[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for label, value in summary:
        ws_sum.append([label, value])
    for row in ws_sum.iter_rows(min_row=2, min_col=2, max_col=2):
        for cell in row:
            if isinstance(cell.value, (int, float)) and abs(cell.value) >= 1000:
                cell.number_format = "#,##0"
    ws_sum.column_dimensions["A"].width = 62
    ws_sum.column_dimensions["B"].width = 16

    ws_trend = wb.create_sheet("DSO Trend")
    write_sheet(ws_trend, DSO_FIELDS, trend)
    if len(trend) > 1:
        chart = LineChart()
        chart.title = "DSO vs. best-possible DSO (days)"
        chart.height, chart.width = 8, 18
        chart.add_data(Reference(ws_trend, min_col=6, max_col=7, min_row=1, max_row=len(trend) + 1), titles_from_data=True)
        chart.set_categories(Reference(ws_trend, min_col=1, min_row=2, max_row=len(trend) + 1))
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.x_axis.tickLblSkip = 3
        ws_trend.add_chart(chart, "I2")

    ws_age = wb.create_sheet("Ageing")
    write_sheet(ws_age, AGEING_FIELDS, ageing)
    bar = BarChart()
    bar.title = "Open receivables by days past due"
    bar.height, bar.width = 8, 14
    bar.add_data(Reference(ws_age, min_col=3, min_row=1, max_row=len(ageing) + 1), titles_from_data=True)
    bar.set_categories(Reference(ws_age, min_col=1, min_row=2, max_row=len(ageing) + 1))
    bar.legend = None
    bar.x_axis.delete = False
    bar.y_axis.delete = False
    ws_age.add_chart(bar, "G2")

    ws_prof = wb.create_sheet("Customer Profiles")
    write_sheet(ws_prof, PROFILE_FIELDS, profiles)
    highlight_rows(ws_prof, PROFILE_FIELDS, "behaviour", lambda v: v == "Chronic", RISK_FILL)
    highlight_rows(ws_prof, PROFILE_FIELDS, "behaviour", lambda v: v == "Slow", WARN_FILL)

    ws_dun = wb.create_sheet("Dunning List")
    write_sheet(ws_dun, DUNNING_FIELDS, dunning)
    highlight_rows(ws_dun, DUNNING_FIELDS, "bucket", lambda v: v == "Over 90 days", RISK_FILL)
    highlight_rows(ws_dun, DUNNING_FIELDS, "cumulative_cash_pct", lambda v: isinstance(v, (int, float)) and v <= 50, GOOD_FILL)

    return wb


def main() -> None:
    parser = argparse.ArgumentParser(description="Receivables ageing, DSO and collections priorities; write results to Excel.")
    parser.add_argument("--input", type=str, default=VALIDATED_DATA_PATH, help="Path to the validated CSV")
    parser.add_argument("--output", type=str, default=OUTPUT_WORKBOOK_PATH, help="Path to write the Excel workbook to")
    parser.add_argument("--as-of", type=str, default=DEFAULT_AS_OF, help=f"Measurement date, YYYY-MM-DD (default: {DEFAULT_AS_OF})")
    parser.add_argument("--financing-rate", type=float, default=0.09, help="Annual cost of financing receivables (default: 0.09)")
    parser.add_argument("--dso-window-days", type=int, default=90, help="Sales window used for DSO and CEI (default: 90)")
    args = parser.parse_args()

    a = Assumptions(args)
    invoices = read_invoices(args.input)
    with open(args.input, newline="", encoding="utf-8") as f:
        input_rows = list(csv.DictReader(f))

    trend = build_dso_trend(invoices, a)
    ageing = build_ageing(invoices, a)
    profiles = build_profiles(invoices, a)
    dunning = build_dunning(invoices, profiles, a)
    summary = build_summary(invoices, trend, ageing, profiles, dunning, a)

    wb = build_workbook(input_rows, summary, trend, ageing, profiles, dunning)
    os.makedirs(os.path.dirname(args.output) or ".", exist_ok=True)
    wb.save(args.output)

    s = dict(summary)
    print(f"Analysed {len(invoices)} invoices from {len(profiles)} customers -> {args.output}")
    print(f"DSO {s['DSO (days)']} days vs best-possible {s['Best-possible DSO (days): nobody late']}; {len(dunning)} overdue invoices to chase.")


if __name__ == "__main__":
    main()
