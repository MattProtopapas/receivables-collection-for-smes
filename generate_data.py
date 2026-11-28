"""Generate a fake invoice and payment ledger with Faker.

Produces a CSV of sales invoices (invoice date, due date, amount, paid date) for a set of
customers over roughly two years, as of a fixed "today". Customers have different payment
habits: most pay roughly on time, some are consistently slow, and a few are chronic late
payers whose invoices sometimes stay open for months. A small percentage of rows are
deliberately corrupted (negative amounts, impossible dates, blanks, a duplicate invoice ID) so
validate_data.py has real work to do - pass --error-rate 0 for a perfectly clean dataset.
"""

import argparse
import csv
import os
import random
from datetime import date, timedelta

from faker import Faker

from receivables_common import CSV_FIELDS, DEFAULT_AS_OF, RAW_DATA_PATH


def make_customers(fake: Faker, n: int) -> list[dict]:
    customers = []
    for k in range(1, n + 1):
        roll = random.random()
        if roll < 0.55:
            profile, mean_delay, spread = "reliable", random.uniform(-3, 4), random.uniform(2, 5)
        elif roll < 0.85:
            profile, mean_delay, spread = "slow", random.uniform(10, 25), random.uniform(5, 10)
        else:
            profile, mean_delay, spread = "chronic", random.uniform(30, 55), random.uniform(10, 20)
        customers.append(
            {
                "customer_id": f"CUS-{k:03d}",
                "customer_name": fake.company(),
                "terms_days": random.choice([30, 30, 45, 60]),
                "avg_invoice": random.lognormvariate(8.2, 0.7),  # median ~3,600
                "invoices_per_month": random.choice([1, 1, 2, 2, 3, 4]),
                "profile": profile,
                "mean_delay": mean_delay,
                "spread": spread,
            }
        )
    return customers


def generate_invoices(customers: list[dict], as_of: date, months: int) -> list[dict]:
    rows: list[dict] = []
    start = as_of - timedelta(days=int(months * 30.4))
    seq = 1
    for c in customers:
        day = start
        while day < as_of:
            n_this_month = max(0, round(random.gauss(c["invoices_per_month"], 0.8)))
            for _ in range(n_this_month):
                inv_date = day + timedelta(days=random.randint(0, 29))
                if inv_date >= as_of:
                    continue
                amount = round(max(150.0, random.gauss(c["avg_invoice"], c["avg_invoice"] * 0.35)), 2)
                due = inv_date + timedelta(days=c["terms_days"])
                paid: date | None = due + timedelta(days=round(random.gauss(c["mean_delay"], c["spread"])))
                paid = max(paid, inv_date + timedelta(days=3))
                # Chronic payers occasionally leave an invoice open for good (disputed / ignored).
                if c["profile"] == "chronic" and random.random() < 0.06:
                    paid = None
                if paid is not None and paid > as_of:
                    paid = None
                rows.append(
                    {
                        "invoice_id": f"INV-{seq:05d}",
                        "customer_id": c["customer_id"],
                        "customer_name": c["customer_name"],
                        "invoice_date": inv_date.isoformat(),
                        "due_date": due.isoformat(),
                        "amount": amount,
                        "paid_date": paid.isoformat() if paid else "",
                    }
                )
                seq += 1
            day += timedelta(days=30)
    rows.sort(key=lambda r: (r["invoice_date"], r["invoice_id"]))
    return rows


def corrupt_row(row: dict) -> dict:
    """Introduce one realistic data-quality issue into a row, in place."""
    issue = random.choice(["negative_amount", "due_before_invoice", "paid_before_invoice", "bad_date", "blank_customer"])
    if issue == "negative_amount":
        row["amount"] = -abs(float(row["amount"]))
    elif issue == "due_before_invoice":
        row["due_date"] = (date.fromisoformat(row["invoice_date"]) - timedelta(days=10)).isoformat()
    elif issue == "paid_before_invoice":
        row["paid_date"] = (date.fromisoformat(row["invoice_date"]) - timedelta(days=5)).isoformat()
    elif issue == "bad_date":
        row["invoice_date"] = "31/02/2026"
    elif issue == "blank_customer":
        row["customer_name"] = ""
    return row


def generate_dataset(customers: int, months: int, as_of: date, error_rate: float, seed: int | None) -> list[dict]:
    if seed is not None:
        random.seed(seed)
        Faker.seed(seed)
    fake = Faker()

    rows = generate_invoices(make_customers(fake, customers), as_of, months)

    n_errors = round(len(rows) * error_rate)
    for row in random.sample(rows, k=min(n_errors, len(rows))):
        corrupt_row(row)

    # Inject a duplicate invoice ID to exercise the validator's duplicate check.
    if error_rate > 0 and len(rows) > 1:
        dup = dict(rows[0])
        dup["invoice_id"] = rows[-1]["invoice_id"]
        rows.append(dup)

    return rows


def write_csv(rows: list[dict], path: str) -> None:
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate a fake invoice ledger for the receivables pipeline.")
    parser.add_argument("--customers", type=int, default=30, help="Number of customers (default: 30)")
    parser.add_argument("--months", type=int, default=24, help="Months of invoice history (default: 24)")
    parser.add_argument("--as-of", type=str, default=DEFAULT_AS_OF, help=f"Ledger date, YYYY-MM-DD (default: {DEFAULT_AS_OF})")
    parser.add_argument(
        "--error-rate",
        type=float,
        default=0.03,
        help="Fraction of rows (0-1) to deliberately corrupt, to exercise validate_data.py (default: 0.03)",
    )
    parser.add_argument("--seed", type=int, default=None, help="Random seed for reproducible output")
    parser.add_argument("--output", type=str, default=RAW_DATA_PATH, help="Path to write the raw CSV to")
    args = parser.parse_args()

    rows = generate_dataset(args.customers, args.months, date.fromisoformat(args.as_of), args.error_rate, args.seed)
    write_csv(rows, args.output)
    print(f"Generated {len(rows)} rows ({round(args.error_rate * 100)}% target error rate) -> {args.output}")


if __name__ == "__main__":
    main()
