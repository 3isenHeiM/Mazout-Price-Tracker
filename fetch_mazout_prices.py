#!/usr/bin/env python3
"""
Fetch Jasmin Mazout "Tarifs Mazout" page, extract the "Gasoil Eco+" prices,
and append a row to an XLSX file with proper date and numeric formatting.

Columns:
  Date | 500 L | 800 L et + | 1.800 L et +

Usage:
  python3 jasmin_eco_prices_xlsx.py --xlsx prices.xlsx
  python3 jasmin_eco_prices_xlsx.py --url https://www.mazout-jasmin.be/tarifs-mazout/ --xlsx prices.xlsx
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter


DEFAULT_URL = "https://www.mazout-jasmin.be/tarifs-mazout/"
SHEET_NAME = "Gasoil Eco+"

HEADERS = ["Date", "500 L", "800 L et +", "1.800 L et +"]


@dataclass(frozen=True)
class EcoPrices:
    date: dt.date
    p_500: float
    p_800: float
    p_1800: float


def _normalize_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()


def _parse_price_cell_text(s: str) -> float:
    """
    Extract a decimal-like number from a cell text like:
      "0.820 €" or "0,820 €"
    Return float, e.g. 0.82
    """
    text = _normalize_ws(s).replace("\xa0", " ")
    m = re.search(r"(\d+[.,]\d+)", text)
    if not m:
        raise ValueError(f"Could not find a numeric price in: {s!r}")
    return float(m.group(1).replace(",", "."))


def _fetch_html(url: str, timeout_s: int) -> str:
    headers = {
        "User-Agent": "Mozilla/5.0 (compatible; price-tracker/1.0)",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.8",
    }
    resp = requests.get(url, headers=headers, timeout=timeout_s)
    resp.raise_for_status()
    resp.encoding = resp.encoding or "utf-8"
    return resp.text


def _extract_eco_prices_from_table(soup: BeautifulSoup) -> Dict[str, float]:
    """
    Locate the table with headers containing "Gasoil Eco+" and
    return mapping:
      {"500 L": 0.82, "800 L et +": 0.796, "1.800 L et +": 0.766}
    """
    tables = soup.find_all("table")
    if not tables:
        raise ValueError("No <table> elements found on the page.")

    for table in tables:
        rows = table.find_all("tr")
        if not rows:
            continue

        header_idx: Optional[int] = None
        eco_col_idx: Optional[int] = None

        for i, tr in enumerate(rows[:3]):
            cells = tr.find_all(["th", "td"])
            texts = [_normalize_ws(c.get_text(" ", strip=True)) for c in cells]
            for j, t in enumerate(texts):
                if "Gasoil Eco+" in t:
                    header_idx = i
                    eco_col_idx = j
                    break
            if header_idx is not None:
                break

        if header_idx is None or eco_col_idx is None:
            continue

        out: Dict[str, float] = {}
        for tr in rows[header_idx + 1 :]:
            tds = tr.find_all("td")
            if len(tds) <= eco_col_idx:
                continue
            qty = _normalize_ws(tds[0].get_text(" ", strip=True))
            if not qty:
                continue
            eco_text = tds[eco_col_idx].get_text(" ", strip=True)
            try:
                out[qty] = _parse_price_cell_text(eco_text)
            except ValueError:
                continue

        expected = {"500 L", "800 L et +", "1.800 L et +"}
        if expected.issubset(out.keys()):
            return out

    raise ValueError('Could not find the "Gasoil Eco+" pricing table with expected rows.')


def build_prices_from_html(html: str, date_val: dt.date) -> EcoPrices:
    soup = BeautifulSoup(html, "html.parser")
    eco = _extract_eco_prices_from_table(soup)
    return EcoPrices(
        date=date_val,
        p_500=eco["500 L"],
        p_800=eco["800 L et +"],
        p_1800=eco["1.800 L et +"],
    )


def parse_args(argv: List[str]) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Append Jasmin 'Gasoil Eco+' prices to an XLSX.")
    p.add_argument("--url", default=DEFAULT_URL, help=f"Page URL (default: {DEFAULT_URL})")
    p.add_argument("--xlsx", default="eco_prices.xlsx", help="XLSX file path to append to")
    p.add_argument(
        "--date",
        default=None,
        help="Date to record (YYYY-MM-DD). Default: today (local).",
    )
    p.add_argument("--timeout", type=int, default=20, help="HTTP timeout in seconds (default: 20)")
    return p.parse_args(argv)


def _create_workbook(path: Path) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

    # Header row
    ws.append(HEADERS)
    for col_idx, header in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Freeze header
    ws.freeze_panes = "A2"

    # Column widths (nice defaults)
    widths = [12, 10, 12, 12]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(path)
    return wb


def _open_or_create_workbook(path: Path) -> Workbook:
    if path.exists():
        wb = load_workbook(path)
        if SHEET_NAME in wb.sheetnames:
            return wb
        ws = wb.create_sheet(SHEET_NAME)
        ws.append(HEADERS)
        for col_idx, header in enumerate(HEADERS, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.freeze_panes = "A2"
        widths = [12, 10, 12, 12]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
        wb.save(path)
        return wb

    return _create_workbook(path)


def _ensure_formats(ws) -> None:
    """
    Ensure formatting for:
      - Date column: YYYY-MM-DD (centered)
      - Price columns: Euro fr-BE, right-aligned
    """
    # Formats
    date_fmt = "dd/mm/yyyy"
    price_fmt = "# ##0,000 [$€-80C]"

    max_row = ws.max_row
    if max_row < 2:
        return

    for r in range(2, max_row + 1):
        # Date
        c_date = ws.cell(row=r, column=1)
        c_date.number_format = date_fmt
        c_date.alignment = Alignment(horizontal="center")

        # Prices
        for c in (2, 3, 4):
            cell = ws.cell(row=r, column=c)
            cell.number_format = price_fmt
            cell.alignment = Alignment(horizontal="right")


def append_prices_xlsx(xlsx_path: Path, prices: EcoPrices) -> None:
    wb = _open_or_create_workbook(xlsx_path)
    ws = wb[SHEET_NAME]

    ws.append([prices.date, prices.p_500, prices.p_800, prices.p_1800])
    _ensure_formats(ws)

    wb.save(xlsx_path)


def main(argv: List[str]) -> int:
    args = parse_args(argv)

    if args.date is None:
        date_val = dt.date.today()
    else:
        try:
            date_val = dt.date.fromisoformat(args.date)
        except ValueError as exc:
            print(f"Invalid --date {args.date!r}: {exc}", file=sys.stderr)
            return 2

    try:
        html = _fetch_html(args.url, timeout_s=args.timeout)
        prices = build_prices_from_html(html, date_val=date_val)
        append_prices_xlsx(Path(args.xlsx), prices)
    except requests.RequestException as exc:
        print(f"HTTP error: {exc}", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"Parse/write error: {exc}", file=sys.stderr)
        return 1

    print(
        f"Wrote {args.xlsx} (sheet: {SHEET_NAME}) row: "
        f"{prices.date.isoformat()} | {prices.p_500:.3f} | {prices.p_800:.3f} | {prices.p_1800:.3f}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
