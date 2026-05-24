"""Generate weekly invoices from the GTT Digital C2C Excel template."""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass
from datetime import date, datetime, timedelta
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
class WeekEntry:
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


def parse_date(value: str) -> date:
    value = value.strip()
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            continue
    raise ValueError(
        f"Invalid date '{value}'. Use YYYY-MM-DD, MM/DD/YYYY, or DD/MM/YYYY."
    )


def _normalize_header(name: str) -> str:
    return re.sub(r"[\s_]+", "_", name.strip().lower())


def _column_index(headers: list[str], aliases: set[str]) -> int:
    for index, header in enumerate(headers):
        if _normalize_header(header) in aliases:
            return index
    raise ValueError(
        f"CSV must include one of these columns: {', '.join(sorted(aliases))}. "
        f"Found: {', '.join(headers)}"
    )


def load_hours_csv(csv_path: Path) -> list[WeekEntry]:
    if not csv_path.exists():
        raise FileNotFoundError(f"CSV file not found: {csv_path}")

    entries: list[WeekEntry] = []
    with csv_path.open(newline="", encoding="utf-8-sig") as handle:
        reader = csv.reader(handle)
        try:
            headers = next(reader)
        except StopIteration as exc:
            raise ValueError(f"CSV file is empty: {csv_path}") from exc

        week_col = _column_index(
            headers,
            {"week_ending", "weekending", "end_of_week", "week_end"},
        )
        hours_col = _column_index(headers, {"hours", "total_hours", "number_of_hours"})

        invoice_date_col = None
        invoice_number_col = None
        amount_paid_col = None
        normalized = {_normalize_header(h): i for i, h in enumerate(headers)}
        if "invoice_date" in normalized:
            invoice_date_col = normalized["invoice_date"]
        if "invoice_number" in normalized:
            invoice_number_col = normalized["invoice_number"]
        if "amount_paid" in normalized:
            amount_paid_col = normalized["amount_paid"]

        for line_number, row in enumerate(reader, start=2):
            if not row or all(not cell.strip() for cell in row):
                continue
            if len(row) <= max(week_col, hours_col):
                raise ValueError(f"Line {line_number}: not enough columns")

            week_raw = row[week_col].strip()
            hours_raw = row[hours_col].strip()
            if not week_raw or not hours_raw:
                raise ValueError(
                    f"Line {line_number}: week_ending and hours are required"
                )

            entry = WeekEntry(
                week_ending=parse_date(week_raw),
                hours=float(hours_raw),
            )
            if invoice_date_col is not None and row[invoice_date_col].strip():
                entry.invoice_date = parse_date(row[invoice_date_col])
            if invoice_number_col is not None and row[invoice_number_col].strip():
                entry.invoice_number = row[invoice_number_col].strip()
            if amount_paid_col is not None and row[amount_paid_col].strip():
                entry.amount_paid = float(row[amount_paid_col])

            entries.append(entry)

    if not entries:
        raise ValueError(f"No invoice rows found in CSV: {csv_path}")

    return entries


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


def generate_invoices_from_csv(
    config_path: Path,
    csv_path: Path,
    output_dir: Path | None = None,
) -> list[Path]:
    raw = load_config(config_path)
    contractor, billing, template_path, default_output_dir = parse_config(raw)

    if not template_path.is_absolute():
        template_path = config_path.parent / template_path
    if not default_output_dir.is_absolute():
        default_output_dir = config_path.parent / default_output_dir

    resolved_output_dir = output_dir or default_output_dir
    if not resolved_output_dir.is_absolute():
        resolved_output_dir = config_path.parent / resolved_output_dir

    if not csv_path.is_absolute():
        csv_path = config_path.parent / csv_path

    entries = load_hours_csv(csv_path)
    generated: list[Path] = []

    for entry in entries:
        invoice_number = entry.invoice_number or next_invoice_number(
            resolved_output_dir, entry.week_ending
        )
        invoice = InvoiceInput(
            week_ending=entry.week_ending,
            hours=entry.hours,
            invoice_date=entry.invoice_date,
            invoice_number=invoice_number,
            amount_paid=entry.amount_paid,
        )
        output_path = resolved_output_dir / f"{invoice_number}.xlsx"
        generate_invoice(template_path, output_path, contractor, billing, invoice)
        generated.append(output_path)

    return generated
