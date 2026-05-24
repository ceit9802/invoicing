"""Generate weekly invoices from the GTT Digital C2C Excel template."""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path

import openpyxl
import yaml


@dataclass
class ContractorInfo:
    name: str
    company_name: str
    company_address: str
    gst_hst_number: str


@dataclass
class BillingInfo:
    hourly_rate: float
    gst_hst_rate: float


@dataclass
class InvoiceInput:
    week_ending: date
    hours: float
    invoice_date: date | None = None
    invoice_number: str | None = None
    amount_paid: float = 0.0


@dataclass
class InvoiceTotals:
    subtotal: float
    gst_hst: float
    total_charges: float
    current_balance: float


# Cell coordinates in the Excel template.
CELLS = {
    "contractor_name": "B3",
    "company_name": "A4",
    "company_address": "A5",
    "gst_hst_number": "B9",
    "invoice_date": "D13",
    "invoice_number": "D15",
    "week_ending": "A18",
    "hours": "B20",
    "hourly_rate": "C20",
    "total_payment": "D20",
    "gst_hst_tax": "D25",
    "total_current_charges": "D26",
    "amount_paid": "D30",
    "current_charges": "D31",
    "current_balance": "D34",
}


def load_config(config_path: Path) -> dict:
    with config_path.open(encoding="utf-8") as handle:
        return yaml.safe_load(handle)


def parse_config(raw: dict) -> tuple[ContractorInfo, BillingInfo, Path, Path]:
    contractor = ContractorInfo(**raw["contractor"])
    billing = BillingInfo(**raw["billing"])
    template = Path(raw["paths"]["template"])
    output_dir = Path(raw["paths"]["output_dir"])
    return contractor, billing, template, output_dir


def week_start(week_ending: date) -> date:
    """Return the first day of the 7-day period ending on ``week_ending``."""
    return week_ending - timedelta(days=6)


def default_week_ending(reference: date | None = None) -> date:
    """Most recent Friday on or before ``reference`` (defaults to today)."""
    today = reference or date.today()
    days_since_friday = (today.weekday() - 4) % 7
    return today - timedelta(days=days_since_friday)


def format_week_period(week_ending: date) -> str:
    start = week_start(week_ending)
    return f"{start.strftime('%B %d, %Y')} - {week_ending.strftime('%B %d, %Y')}"


def calculate_totals(
    hours: float,
    hourly_rate: float,
    gst_hst_rate: float,
    amount_paid: float = 0.0,
) -> InvoiceTotals:
    subtotal = round(hours * hourly_rate, 2)
    gst_hst = round(subtotal * gst_hst_rate, 2)
    total_charges = round(subtotal + gst_hst, 2)
    current_balance = round(total_charges - amount_paid, 2)
    return InvoiceTotals(subtotal, gst_hst, total_charges, current_balance)


def next_invoice_number(output_dir: Path, week_ending: date) -> str:
    """Build INV-YYYY-Www from ISO week, incrementing if that file already exists."""
    iso = week_ending.isocalendar()
    base = f"INV-{iso.year}-W{iso.week:02d}"
    if not output_dir.exists():
        return base

    pattern = re.compile(rf"^{re.escape(base)}(?:-(\d+))?\.xlsx$")
    suffixes = [0]
    for path in output_dir.glob(f"{base}*.xlsx"):
        match = pattern.match(path.name)
        if match:
            suffixes.append(int(match.group(1) or 0))

    suffix = max(suffixes)
    if suffix == 0:
        return base
    return f"{base}-{suffix + 1}"


def _set_currency(cell, value: float) -> None:
    cell.value = value
    cell.number_format = '"$"#,##0.00'


def _set_text(cell, value: str) -> None:
    cell.value = value


def fill_invoice_workbook(
    workbook: openpyxl.Workbook,
    contractor: ContractorInfo,
    billing: BillingInfo,
    invoice: InvoiceInput,
) -> InvoiceTotals:
    sheet = workbook.active
    invoice_date = invoice.invoice_date or invoice.week_ending
    totals = calculate_totals(
        invoice.hours,
        billing.hourly_rate,
        billing.gst_hst_rate,
        invoice.amount_paid,
    )

    _set_text(sheet[CELLS["contractor_name"]], contractor.name)
    _set_text(sheet[CELLS["company_name"]], contractor.company_name)
    _set_text(sheet[CELLS["company_address"]], contractor.company_address)
    _set_text(sheet[CELLS["gst_hst_number"]], contractor.gst_hst_number)

    _set_text(sheet[CELLS["invoice_date"]], invoice_date.strftime("%B %d, %Y"))
    _set_text(sheet[CELLS["invoice_number"]], invoice.invoice_number or "")
    _set_text(sheet[CELLS["week_ending"]], format_week_period(invoice.week_ending))

    sheet[CELLS["hours"]].value = invoice.hours
    sheet[CELLS["hours"]].number_format = "0.00"

    _set_currency(sheet[CELLS["hourly_rate"]], billing.hourly_rate)
    _set_currency(sheet[CELLS["total_payment"]], totals.subtotal)
    _set_currency(sheet[CELLS["gst_hst_tax"]], totals.gst_hst)
    _set_currency(sheet[CELLS["total_current_charges"]], totals.total_charges)

    if invoice.amount_paid:
        _set_currency(sheet[CELLS["amount_paid"]], invoice.amount_paid)

    _set_currency(sheet[CELLS["current_charges"]], totals.total_charges)
    _set_currency(sheet[CELLS["current_balance"]], totals.current_balance)

    return totals


def generate_invoice(
    template_path: Path,
    output_path: Path,
    contractor: ContractorInfo,
    billing: BillingInfo,
    invoice: InvoiceInput,
) -> InvoiceTotals:
    if not template_path.exists():
        raise FileNotFoundError(f"Template not found: {template_path}")

    workbook = openpyxl.load_workbook(template_path)
    totals = fill_invoice_workbook(workbook, contractor, billing, invoice)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    workbook.close()

    return totals


def generate_weekly_invoice(
    config_path: Path,
    hours: float,
    week_ending: date | None = None,
    invoice_date: date | None = None,
    invoice_number: str | None = None,
    amount_paid: float = 0.0,
    output_path: Path | None = None,
) -> Path:
    raw = load_config(config_path)
    contractor, billing, template_path, output_dir = parse_config(raw)

    if not template_path.is_absolute():
        template_path = config_path.parent / template_path
    if not output_dir.is_absolute():
        output_dir = config_path.parent / output_dir

    resolved_week_ending = week_ending or default_week_ending()
    resolved_invoice_number = invoice_number or next_invoice_number(
        output_dir, resolved_week_ending
    )

    invoice = InvoiceInput(
        week_ending=resolved_week_ending,
        hours=hours,
        invoice_date=invoice_date,
        invoice_number=resolved_invoice_number,
        amount_paid=amount_paid,
    )

    if output_path is None:
        output_path = output_dir / f"{resolved_invoice_number}.xlsx"

    generate_invoice(template_path, output_path, contractor, billing, invoice)
    return output_path
