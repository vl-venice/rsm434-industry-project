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
OPTIONAL_METRICS = ("VOLATILITY",)
OUTPUT_METRICS = (*METRICS, *OPTIONAL_METRICS)
VOLATILITY_INDEX = OUTPUT_METRICS.index("VOLATILITY")
HEADERS = ("TICKER", "DATES", *OUTPUT_METRICS, "INTERLISTED")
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
) -> list[tuple[str, tuple[int, ...]]]:
    if not second_row or second_row[0] != "DATES":
        raise ValueError(f"{sheet_name}: expected DATES in cell A2")

    ticker_positions = [
        index
        for index, value in enumerate(first_row[:max_column])
        if index > 0 and isinstance(value, str) and value.strip()
    ]
    blocks: list[tuple[str, tuple[int, ...]]] = []
    for position, start in enumerate(ticker_positions):
        end = (
            ticker_positions[position + 1]
            if position + 1 < len(ticker_positions)
            else max_column
        )
        metric_columns: dict[str, int] = {}
        for column in range(start, end):
            metric = second_row[column] if column < len(second_row) else None
            if metric in OUTPUT_METRICS:
                if metric in metric_columns:
                    raise ValueError(
                        f"{sheet_name}: duplicate {metric} header for "
                        f"{first_row[start]} at column {column + 1}"
                    )
                metric_columns[metric] = column

        missing_metrics = [metric for metric in METRICS if metric not in metric_columns]
        if missing_metrics:
            raise ValueError(
                f"{sheet_name}: missing metrics for {first_row[start]}: "
                f"{', '.join(missing_metrics)}"
            )
        blocks.append(
            (
                first_row[start].strip(),
                tuple(
                    metric_columns.get(metric, -1)
                    for metric in OUTPUT_METRICS
                ),
            )
        )
    return blocks


def merge_stock_data(input_path: Path, output_path: Path) -> int:
    if not input_path.is_file():
        raise FileNotFoundError(f"Input workbook not found: {input_path}")
    if input_path.resolve() == output_path.resolve():
        raise ValueError("Input and output workbook paths must be different")

    source = load_workbook(input_path, read_only=True, data_only=True)
    output: Workbook | None = None
    try:
        missing_sheets = [
            name for name, _ in SOURCE_SHEETS if name not in source.sheetnames
        ]
        if missing_sheets:
            raise ValueError(
                f"{input_path.name}: missing source sheets: {', '.join(missing_sheets)}"
            )

        sheet_blocks: dict[str, list[tuple[str, tuple[int, ...]]]] = {}
        volatility_values: dict[tuple[str, object], object] = {}
        for sheet_name, _ in SOURCE_SHEETS:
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
            sheet_blocks[sheet_name] = blocks

            for row_number, row in enumerate(
                sheet.iter_rows(min_row=3, values_only=True),
                start=3,
            ):
                if not row or row[0] is None:
                    continue
                for ticker, metric_columns in blocks:
                    if any(
                        column >= len(row)
                        for column in metric_columns
                        if column >= 0
                    ):
                        raise ValueError(
                            f"{sheet_name}, row {row_number}: incomplete data "
                            f"for {ticker}"
                        )
                    volatility_column = metric_columns[VOLATILITY_INDEX]
                    if volatility_column >= 0:
                        volatility = row[volatility_column]
                        if volatility is not None:
                            volatility_values[(ticker, row[0])] = volatility

        output_path.parent.mkdir(parents=True, exist_ok=True)
        output = Workbook(write_only=True)
        merged = output.create_sheet("merged_data")
        merged.append(HEADERS)
        observation_count = 0
        seen_tickers: set[str] = set()
        for sheet_name, interlisted in SOURCE_SHEETS:
            sheet = source[sheet_name]
            blocks = sheet_blocks[sheet_name]
            blocks = [
                (ticker, metric_columns)
                for ticker, metric_columns in blocks
                if ticker not in seen_tickers
            ]
            seen_tickers.update(ticker for ticker, _ in blocks)

            for row in sheet.iter_rows(min_row=3, values_only=True):
                date = row[0] if row else None
                if date is None:
                    continue
                for ticker, metric_columns in blocks:
                    values = list(
                        row[column] if column >= 0 else None
                        for column in metric_columns
                    )
                    if values[VOLATILITY_INDEX] is None:
                        values[VOLATILITY_INDEX] = volatility_values.get((ticker, date))
                    merged.append((ticker, date, *values, interlisted))
                    observation_count += 1

        output.save(output_path)
    finally:
        source.close()
        if output is not None:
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
        default=Path(__file__).with_name("merged_stock_data.xlsx"),
    )
    args = parser.parse_args()

    count = merge_stock_data(args.input, args.output)
    print(f"Saved {count:,} ticker/date rows to {args.output}")


if __name__ == "__main__":
    main()
