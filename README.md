# Weekly Invoicing

Generate weekly invoices for GTT Digital Corp using the provided Excel template.

## Setup

1. Create a virtual environment (recommended):

   ```bash
   python -m venv .venv
   .venv\Scripts\activate        # Windows
   source .venv/bin/activate     # macOS/Linux
   ```

2. Install dependencies:

   ```bash
   pip install -r requirements.txt
   ```

3. Create your config file:

   ```bash
   copy config.example.yaml config.yaml
   ```

   Edit `config.yaml` with your name, company details, GST/HST number, and hourly rate.

## Usage

Generate an invoice for the current week (40 hours):

```bash
python generate_invoice.py 40
```

Specify a week ending date (Friday):

```bash
python generate_invoice.py 37.5 --week-ending 2026-05-23
```

Custom invoice date and output path:

```bash
python generate_invoice.py 40 --invoice-date 2026-05-20 --output output/my-invoice.xlsx
```

Generate multiple invoices from a CSV file:

```bash
python generate_invoice.py --csv hours.example.csv
```

The CSV must have a header row with `week_ending` and `hours` columns. Optional columns: `invoice_date`, `invoice_number`, `amount_paid`.

```csv
week_ending,hours
2026-05-09,40
2026-05-16,37.5
2026-05-23,40
```

### Options

| Option | Description |
|--------|-------------|
| `hours` | Total billable hours for one invoice (omit when using `--csv`) |
| `--csv` | CSV file with `week_ending` and `hours` for batch generation |
| `--config` | Config file path (default: `config.yaml`) |
| `--week-ending` | Week ending date, typically Friday (default: most recent Friday) |
| `--invoice-date` | Invoice date (default: week ending date) |
| `--invoice-number` | Invoice number (default: auto-generated, e.g. `INV-2026-W21`) |
| `--amount-paid` | Amount already paid (default: 0) |
| `--output` | Output file (single) or directory (CSV batch). Default: `output/` |

## Template

The generator fills these fields in `GTT Digital C2C Invoice Template.xlsx`:

- Contractor name, company name, address, and GST/HST number
- Invoice date and number
- Week ending period (Monday through Sunday)
- Hours, hourly rate, and payment totals
- GST/HST tax, total charges, and balance

Generated invoices are saved to the `output/` folder by default.

## Calculations

- **Subtotal** = hours × hourly rate
- **GST/HST** = subtotal × GST/HST rate (from config)
- **Total charges** = subtotal + GST/HST
- **Current balance** = total charges − amount paid
