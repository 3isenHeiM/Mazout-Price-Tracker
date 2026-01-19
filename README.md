# Jasmin Mazout – Gasoil Eco+ Price Tracker

This tool fetches the **Gasoil Eco+** fuel prices from the Jasmin Mazout website and appends them to an **Excel (.xlsx)** file with **proper Belgian (fr-BE) formatting** for both dates and prices.

It is designed to be simple, robust, and automation-friendly (cron/systemd timers, CI jobs, etc.).

---

## Features

- Scrapes the official *Tarifs Mazout* page
- Extracts **Gasoil Eco+** prices for:
  - 500 L
  - 800 L et +
  - 1.800 L et +
- Appends data to an XLSX file (no overwrites)
- Proper Excel data types:
  - **Date** → real Excel date
  - **Prices** → real numeric values
- Enforced **Belgian formatting (fr-BE)**:
  - Decimal separator: `,`
  - Thousands separator: space
  - Currency: `€`
- Correct numeric alignment (prices right-aligned)

---

## Output Format

Excel sheet name: **`Gasoil Eco+`**

| Date       | 500 L (€) | 800 L et + (€) | 1.800 L et + (€) |
|------------|-----------|----------------|------------------|
| 2026-01-19 |      0,820 € |      0,796 € |      0,766 € |

- Dates are stored as Excel dates
- Prices are stored as numbers (usable in formulas, charts, pivots)

---

## Requirements

- Python **3.9+**
- A working **virtual environment (venv)**
- A `requirements.txt` file (provided with this project)

---

## Setup (venv)

From the project root:

```bash
python3 -m venv .venv
. .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

Quick sanity check

```bash
. .venv/bin/activate
python jasmin_eco_prices_xlsx.py --xlsx eco_prices.xlsx
```

## Usage

Run inside the venv:
```bash
. .venv/bin/activate
python jasmin_eco_prices_xlsx.py --xlsx eco_prices.xlsx
```

Specify a custom date (useful for backfilling):
```bash
. .venv/bin/activate
python jasmin_eco_prices_xlsx.py --date 2026-01-19 --xlsx eco_prices.xlsx
```

Custom URL (if needed):
```bash
. .venv/bin/activate
python jasmin_eco_prices_xlsx.py \
  --url https://www.mazout-jasmin.be/tarifs-mazout/ \
  --xlsx eco_prices.xlsx
```

Each execution appends **a new row**.

## Notes on Formatting (Important)

The Excel currency format forces fr-BE conventions using: `# ##0,000 [$€-80C]`.

This guarantees correct display regardless of the system or Excel UI language.

Prices remain numeric (no text-based currency hacks).

## Automation

This script is safe to run:
* Daily via cron
* In CI pipelines
* On headless systems

This avoids `source` activate entirely and is the most reliable.

Example cron entry (daily at 08:00):
```bash
0 8 * * * /path/to/project/.venv/bin/python /path/to/project/jasmin_eco_prices_xlsx.py --xlsx /path/to/project/data/eco_prices.xlsx >> /path/to/project/logs/eco_prices.log 2>&1
```
## Provenance & Verification

This project was initially generated with the assistance of ChatGPT,
however all code has been manually reviewed, validated, and tested to ensure:
* Correct parsing logic
* Proper error handling
* Standards-compliant Excel output
* Deterministic formatting behavior

No unverified or auto-executed code is included.