"""Merge Bloomberg stock tickers from Interlisted.xlsx and Noninterlisted.xlsx.

Install the dependency with: python -m pip install openpyxl

The output workbook has separate interlisted and noninterlisted sheets, each
containing one column of unique Bloomberg tickers only: no header or other
source variables. Non-ticker company grouping rows are ignored.
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path
from typing import Iterator

from openpyxl import Workbook, load_workbook


_BLOOMBERG_TICKER = re.compile(
    r"^(?P<symbol>\S+)\s+(?P<market>[A-Z]{1,4})(?:\s+EQUITY)?$",
    re.IGNORECASE,
)


def _header_key(value: object) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value).strip().lower())


def _ticker_column(worksheet) -> tuple[int, int] | None:
    """Return (header row, ticker column), using 1-based indexes."""
    for row_number, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
        ticker_columns = [
            index
            for index, value in enumerate(row, start=1)
            if _header_key(value) in {"ticker", "bloombergticker"}
        ]
        if ticker_columns:
            if len(ticker_columns) != 1:
                raise ValueError(
                    f"{worksheet.title}: ambiguous ticker columns in row {row_number}"
                )
            return row_number, ticker_columns[0]
    return None


def _clean_ticker(value: object) -> str | None:
    """Normalize a Bloomberg ticker, returning None for grouping/header rows."""
    if not isinstance(value, str) or not value.strip():
        return None

    ticker = " ".join(value.strip().upper().split())
    match = _BLOOMBERG_TICKER.fullmatch(ticker)
    if match:
        symbol = match.group("symbol")
        market = match.group("market").upper()
        return f"{symbol} {market} Equity"

    if ticker.endswith(".TO"):
        symbol = ticker[:-3].strip()
        if symbol:
            return f"{symbol} CN Equity"

    # Input sheets contain descriptive grouping rows as well as tickers.
    # Reject malformed ticker-like entries rather than silently losing them.
    if ticker.endswith(" EQUITY"):
        raise ValueError(f"invalid Bloomberg ticker: {value!r}")
    return None


def _read_tickers(path: Path) -> Iterator[tuple[str, str, int]]:
    if not path.is_file():
        raise FileNotFoundError(f"Input workbook not found: {path}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    found_table = False
    try:
        for worksheet in workbook.worksheets:
            columns = _ticker_column(worksheet)
            if columns is None:
                continue
            found_table = True
            header_row, ticker_column = columns

            for row_number, row in enumerate(
                worksheet.iter_rows(min_row=header_row + 1, values_only=True),
                start=header_row + 1,
            ):
                value = row[ticker_column - 1] if len(row) >= ticker_column else None
                try:
                    ticker = _clean_ticker(value)
                except ValueError as exc:
                    raise ValueError(
                        f"{path.name}, sheet {worksheet.title}, row {row_number}: {exc}"
                    ) from exc
                if ticker is not None:
                    yield ticker, worksheet.title, row_number

        if not found_table:
            raise ValueError(f"{path.name}: could not find a Ticker column")
    finally:
        workbook.close()


def merge_tickers(
    interlisted: Path, noninterlisted: Path, output: Path
) -> tuple[int, int]:
    ticker_lists: list[list[str]] = []
    for source in (interlisted, noninterlisted):
        tickers: list[str] = []
        seen: set[str] = set()
        for ticker, _, _ in _read_tickers(source):
            if ticker not in seen:
                tickers.append(ticker)
                seen.add(ticker)
        ticker_lists.append(tickers)

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "interlisted"
    for ticker in ticker_lists[0]:
        worksheet.append([ticker])

    worksheet = workbook.create_sheet("noninterlisted")
    for ticker in ticker_lists[1]:
        worksheet.append([ticker])

    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    return len(ticker_lists[0]), len(ticker_lists[1])


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--interlisted",
        type=Path,
        default=Path(__file__).with_name("Interlisted.xlsx"),
    )
    parser.add_argument(
        "--noninterlisted",
        type=Path,
        default=Path(__file__).with_name("Noninterlisted.xlsx"),
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).with_name("Merged_Stock_Tickers.xlsx"),
    )
    args = parser.parse_args()

    interlisted_count, noninterlisted_count = merge_tickers(
        args.interlisted, args.noninterlisted, args.output
    )
    print(
        f"Saved {interlisted_count} interlisted and "
        f"{noninterlisted_count} noninterlisted tickers to {args.output}"
    )


if __name__ == "__main__":
    main()
