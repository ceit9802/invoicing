"""Command-line interface for weekly invoice generation."""

from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path

from invoicing.generator import default_week_ending, generate_weekly_invoice


def _parse_date(value: str) -> datetime.date:
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            continue
    raise argparse.ArgumentTypeError(
        f"Invalid date '{value}'. Use YYYY-MM-DD, MM/DD/YYYY, or DD/MM/YYYY."
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Generate a weekly invoice from the GTT Digital C2C Excel template."
    )
    parser.add_argument(
        "hours",
        type=float,
        help="Total billable hours for the week.",
    )
    parser.add_argument(
        "--config",
        type=Path,
        default=Path("config.yaml"),
        help="Path to config YAML (default: config.yaml).",
    )
    parser.add_argument(
        "--week-ending",
        type=_parse_date,
        default=None,
        help="Week ending date (typically Friday). Defaults to the most recent Friday.",
    )
    parser.add_argument(
        "--invoice-date",
        type=_parse_date,
        default=None,
        help="Invoice date. Defaults to the week ending date.",
    )
    parser.add_argument(
        "--invoice-number",
        default=None,
        help="Invoice number. Auto-generated if omitted.",
    )
    parser.add_argument(
        "--amount-paid",
        type=float,
        default=0.0,
        help="Amount already paid toward this invoice.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Output file path. Defaults to output/<invoice-number>.xlsx.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if not args.config.exists():
        parser.error(
            f"Config file not found: {args.config}. "
            "Copy config.example.yaml to config.yaml and fill in your details."
        )

    output_path = generate_weekly_invoice(
        config_path=args.config,
        hours=args.hours,
        week_ending=args.week_ending,
        invoice_date=args.invoice_date,
        invoice_number=args.invoice_number,
        amount_paid=args.amount_paid,
        output_path=args.output,
    )

    week_ending = args.week_ending or default_week_ending()
    print(f"Invoice saved to: {output_path.resolve()}")
    print(f"Week ending: {week_ending.strftime('%B %d, %Y')}")
    print(f"Hours: {args.hours:.2f}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
