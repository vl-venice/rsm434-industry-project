"""Merge Bloomberg stock-data tabs into one ticker/date observation table.

Run ``python merge_stock_data.py`` from any directory. By default, the script
reads ``stock_data.xlsx`` beside this file and writes ``merged_stock_data.xlsx``.
Install the dependency with ``python -m pip install openpyxl`` if needed.
"""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook, load_workbook


METRICS = (
    "PX_LAST",
    "PX_BID",
    "PX_ASK",
    "PX_VOLUME",
    "CUR_MKT_CAP",
    "PX_HIGH",
    "PX_LOW",
    "TURNOVER",
    "EQY_SH_OUT",
)
HEADERS = ("TICKER", "DATES", *METRICS, "INTERLISTED")
SOURCE_SHEETS = (
    ("interlisted_1", "yes"),
    ("noninterlisted_1", "no"),
    ("noninterlisted_2", "no"),
    ("noninterlisted_3", "no"),
    ("noninterlisted_4", "no"),
)


def _ticker_blocks(
    sheet_name: str,
    first_row: Sequence[object],
    second_row: Sequence[object],
    max_column: int,
) -> list[tuple[str, int]]:
    if not second_row or second_row[0] != "DATES":
        raise ValueError(f"{sheet_name}: expected DATES in cell A2")

    blocks: list[tuple[str, int]] = []
    for start in range(1, max_column, len(METRICS)):
        ticker = first_row[start] if start < len(first_row) else None
        metric_headers = second_row[start : start + len(METRICS)]
        if tuple(metric_headers) != METRICS:
            raise ValueError(
                f"{sheet_name}: unexpected metric headers at column {start + 1}"
            )
        if isinstance(ticker, str) and ticker.strip():
            blocks.append((ticker.strip(), start))
    return blocks


def merge_stock_data(input_path: Path, output_path: Path) -> int:
    if not input_path.is_file():
        raise FileNotFoundError(f"Input workbook not found: {input_path}")
    if input_path.resolve() == output_path.resolve():
        raise ValueError("Input and output workbook paths must be different")

    source = load_workbook(input_path, read_only=True, data_only=True)
    output = Workbook(write_only=True)
    merged = output.create_sheet("merged_data")
    merged.append(HEADERS)
    observation_count = 0

    try:
        missing_sheets = [
            name for name, _ in SOURCE_SHEETS if name not in source.sheetnames
        ]
        if missing_sheets:
            raise ValueError(
                f"{input_path.name}: missing source sheets: {', '.join(missing_sheets)}"
            )

        seen_tickers: set[str] = set()
        for sheet_name, interlisted in SOURCE_SHEETS:
            sheet = source[sheet_name]
            header_rows = list(
                sheet.iter_rows(min_row=1, max_row=2, values_only=True)
            )
            blocks = _ticker_blocks(
                sheet_name,
                header_rows[0],
                header_rows[1],
                sheet.max_column,
            )
            blocks = [
                (ticker, start)
                for ticker, start in blocks
                if ticker not in seen_tickers
            ]
            seen_tickers.update(ticker for ticker, _ in blocks)

            for row in sheet.iter_rows(min_row=3, values_only=True):
                date = row[0] if row else None
                if date is None:
                    continue
                for ticker, start in blocks:
                    values = row[start : start + len(METRICS)]
                    if len(values) != len(METRICS):
                        raise ValueError(
                            f"{sheet_name}: incomplete data for {ticker} on {date}"
                        )
                    merged.append((ticker, date, *values, interlisted))
                    observation_count += 1

        output_path.parent.mkdir(parents=True, exist_ok=True)
        output.save(output_path)
    finally:
        source.close()
        output.close()

    return observation_count


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--input",
        type=Path,
        default=Path(__file__).with_name("stock_data.xlsx"),
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).with_name("stock_database.xlsx"),
    )
    args = parser.parse_args()

    count = merge_stock_data(args.input, args.output)
    print(f"Saved {count:,} ticker/date rows to {args.output}")


if __name__ == "__main__":
    main()
