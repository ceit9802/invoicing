"""Command-line interface for weekly invoice generation."""

from __future__ import annotations

import argparse
from pathlib import Path

from invoicing.generator import (
    default_week_ending,
    generate_invoices_from_csv,
    generate_weekly_invoice,
    parse_date,
)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Generate weekly invoices from the GTT Digital C2C Excel template."
    )
    parser.add_argument(
        "hours",
        nargs="?",
        type=float,
        help="Total billable hours for a single invoice.",
    )
    parser.add_argument(
        "--csv",
        type=Path,
        help="CSV file with week_ending and hours columns to generate multiple invoices.",
    )
    parser.add_argument(
        "--config",
        type=Path,
        default=Path("config.yaml"),
        help="Path to config YAML (default: config.yaml).",
    )
    parser.add_argument(
        "--week-ending",
        type=parse_date,
        default=None,
        help="Week ending date (typically Friday). Defaults to the most recent Friday.",
    )
    parser.add_argument(
        "--invoice-date",
        type=parse_date,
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
        help="Output file or directory. Single invoice: file path. CSV batch: output directory.",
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

    if args.csv and args.hours is not None:
        parser.error("Provide either hours for one invoice or --csv, not both.")

    if args.csv:
        try:
            output_paths = generate_invoices_from_csv(
                config_path=args.config,
                csv_path=args.csv,
                output_dir=args.output,
            )
        except (ValueError, FileNotFoundError) as exc:
            parser.error(str(exc))

        print(f"Generated {len(output_paths)} invoice(s):")
        for path in output_paths:
            print(f"  {path.resolve()}")
        return 0

    if args.hours is None:
        parser.error("Provide hours for one invoice or --csv for batch generation.")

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
