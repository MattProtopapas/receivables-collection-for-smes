"""Shared constants and data model for the receivables ageing and collections tool.

Used by generate_data.py, validate_data.py, and analyze_receivables.py so all
three scripts agree on what a valid invoice record looks like.
"""

from datetime import date

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator

DEFAULT_AS_OF = "2026-11-30"  # the "today" of the demo ledger: open invoices are measured at this date

RAW_DATA_PATH = "data/invoices_raw.csv"
VALIDATED_DATA_PATH = "data/invoices_validated.csv"
VALIDATION_REPORT_PATH = "data/validation_report.txt"
OUTPUT_WORKBOOK_PATH = "output/receivables_analysis.xlsx"

CSV_FIELDS = [
    "invoice_id",
    "customer_id",
    "customer_name",
    "invoice_date",
    "due_date",
    "amount",
    "paid_date",
]


class Invoice(BaseModel):
    """One sales invoice. A blank paid_date means the invoice is still open."""

    model_config = ConfigDict(extra="ignore")

    invoice_id: str = Field(min_length=1)
    customer_id: str = Field(min_length=1)
    customer_name: str = Field(min_length=1)
    invoice_date: date
    due_date: date
    amount: float = Field(gt=0)
    paid_date: date | None = None

    @field_validator("paid_date", mode="before")
    @classmethod
    def blank_means_unpaid(cls, v):
        return None if v in ("", None) else v

    @model_validator(mode="after")
    def dates_in_order(self):
        if self.due_date < self.invoice_date:
            raise ValueError("due_date is before invoice_date")
        if self.paid_date is not None and self.paid_date < self.invoice_date:
            raise ValueError("paid_date is before invoice_date")
        return self
