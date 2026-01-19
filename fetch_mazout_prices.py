#!/usr/bin/env python3
"""
Fetch Jasmin Mazout "Tarifs Mazout" page, extract the "Gasoil Eco+" prices,
and append a row to a CSV like:

date,"500 L","800 L et +","1.800 L et +"

Usage:
  python3 jasmin_eco_prices.py --csv prices.csv
  python3 jasmin_eco_prices.py --url https://www.mazout-jasmin.be/tarifs-mazout/ --csv prices.csv
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Tuple

import requests
from bs4 import BeautifulSoup


DEFAULT_URL = "https://www.mazout-jasmin.be/tarifs-mazout/"


@dataclass(frozen=True)
class EcoPrices:
    date_iso: str
    p_500: str
    p_800: str
    p_1800: str


def _normalize_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()


def _parse_price_cell_text(s: str) -> str:
    """
    Extract a decimal-like number from a cell text like:
      "0.820 €" or "0,820 €"
    Return as a dot-decimal string, e.g. "0.820"
    """
    text = _normalize_ws(s).replace("\xa0", " ")
    m = re.search(r"(\d+[.,]\d+)", text)
    if not m:
        raise ValueError(f"Could not find a numeric price in: {s!r}")
    return m.group(1).replace(",", ".")


def _fetch_html(url: str, timeout_s: int) -> str:
    headers = {
        "User-Agent": "Mozilla/5.0 (compatible; price-tracker/1.0)",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.8",
    }
    resp = requests.get(url, headers=headers, timeout=timeout_s)
    resp.raise_for_status()
    # requests usually guesses correctly, but force utf-8 fallback.
    resp.encoding = resp.encoding or "utf-8"
    return resp.text


def _extract_eco_prices_from_table(soup: BeautifulSoup) -> Dict[str, str]:
    """
    Locate the table with headers containing "Gasoil Eco+" and
    return mapping:
      {"500 L": "0.820", "800 L et +": "0.796", "1.800 L et +": "0.766"}
    """
    tables = soup.find_all("table")
    if not tables:
        raise ValueError("No <table> elements found on the page.")

    for table in tables:
        rows = table.find_all("tr")
        if not rows:
            continue

        # Find header row containing "Gasoil Eco+"
        header_idx = None
        eco_col_idx = None

        for i, tr in enumerate(rows[:3]):  # header is near the top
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

        # Parse remaining rows: first column is quantity label; eco_col is price
        out: Dict[str, str] = {}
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
                # Skip non-price rows
                continue

        # Only accept if it contains at least the 3 expected keys
        expected = {"500 L", "800 L et +", "1.800 L et +"}
        if expected.issubset(out.keys()):
            return out

    raise ValueError('Could not find the "Gasoil Eco+" pricing table with expected rows.')


def _ensure_csv_header(path: Path, fieldnames: List[str]) -> None:
    if path.exists() and path.stat().st_size > 0:
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, quoting=csv.QUOTE_MINIMAL)
        writer.writeheader()


def append_prices(csv_path: Path, prices: EcoPrices) -> None:
    fieldnames = ["date", "500 L", "800 L et +", "1.800 L et +"]
    _ensure_csv_header(csv_path, fieldnames)

    row = {
        "date": prices.date_iso,
        "500 L": prices.p_500,
        "800 L et +": prices.p_800,
        "1.800 L et +": prices.p_1800,
    }

    with csv_path.open("a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, quoting=csv.QUOTE_MINIMAL)
        writer.writerow(row)


def build_prices_from_html(html: str, date_iso: str) -> EcoPrices:
    soup = BeautifulSoup(html, "html.parser")
    eco = _extract_eco_prices_from_table(soup)
    return EcoPrices(
        date_iso=date_iso,
        p_500=eco["500 L"],
        p_800=eco["800 L et +"],
        p_1800=eco["1.800 L et +"],
    )


def parse_args(argv: List[str]) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Append Jasmin 'Gasoil Eco+' prices to a CSV.")
    p.add_argument("--url", default=DEFAULT_URL, help=f"Page URL (default: {DEFAULT_URL})")
    p.add_argument("--csv", default="eco_prices.csv", help="CSV file path to append to")
    p.add_argument(
        "--date",
        default=None,
        help="Date to record (YYYY-MM-DD). Default: today (local).",
    )
    p.add_argument("--timeout", type=int, default=20, help="HTTP timeout in seconds (default: 20)")
    return p.parse_args(argv)


def main(argv: List[str]) -> int:
    args = parse_args(argv)

    date_iso = args.date or dt.date.today().isoformat()
    try:
        # Basic validation for --date
        dt.date.fromisoformat(date_iso)
    except ValueError as exc:
        print(f"Invalid --date {date_iso!r}: {exc}", file=sys.stderr)
        return 2

    try:
        html = _fetch_html(args.url, timeout_s=args.timeout)
        prices = build_prices_from_html(html, date_iso=date_iso)
        append_prices(Path(args.csv), prices)
    except requests.RequestException as exc:
        print(f"HTTP error: {exc}", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"Parse/write error: {exc}", file=sys.stderr)
        return 1

    print(
        f"Appended {prices.date_iso}: 500 L={prices.p_500}, "
        f"800 L et +={prices.p_800}, 1.800 L et +={prices.p_1800} -> {args.csv}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
