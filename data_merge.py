"""Merge Bloomberg stock data and create the project database.

Run ``python data_merge.py`` from any directory. The script reads
``bloomberg_extracted_data.xlsx`` beside this file and writes ``project_database.xlsx``.
"""

from __future__ import annotations

import argparse
import math
import tempfile
from numbers import Real
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook, load_workbook


VOLATILITY_SOURCE_NAME = (
    "rolling(std(diff(ln(last(dropna(px_last(dates=range(-60d,0d))),10))))"
    "*sqrt(260)*100,iterationdates=range(2016-10-10,2017-10-10,frq=d))"
)
VOLATILITY_METRIC = "VOLATILITY_30D"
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
OPTIONAL_METRICS = (VOLATILITY_METRIC,)
OUTPUT_METRICS = (*METRICS, *OPTIONAL_METRICS)
VOLATILITY_INDEX = OUTPUT_METRICS.index(VOLATILITY_METRIC)
HEADERS = ("TICKER", "DATES", *OUTPUT_METRICS, "INTERLISTED")
SOURCE_SHEETS = (
    ("interlisted_1", "yes", 2, 3, 4, 1),
    ("noninterlisted_1", "no", 1, 2, 3, 0),
    ("noninterlisted_2", "no", 1, 2, 3, 0),
    ("noninterlisted_3", "no", 1, 2, 3, 0),
    ("noninterlisted_4", "no", 1, 2, 3, 0),
)


def _ticker_blocks(
    sheet_name: str,
    first_row: Sequence[object],
    second_row: Sequence[object],
    max_column: int,
) -> list[tuple[str, tuple[int, ...]]]:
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
            if metric == VOLATILITY_SOURCE_NAME:
                metric = VOLATILITY_METRIC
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
            layout[0] for layout in SOURCE_SHEETS if layout[0] not in source.sheetnames
        ]
        if missing_sheets:
            raise ValueError(
                f"{input_path.name}: missing source sheets: {', '.join(missing_sheets)}"
            )

        sheet_blocks: dict[str, list[tuple[str, tuple[int, ...]]]] = {}
        volatility_values: dict[tuple[str, object], object] = {}
        for (
            sheet_name,
            _,
            ticker_row,
            metric_row,
            first_data_row,
            date_column,
        ) in SOURCE_SHEETS:
            sheet = source[sheet_name]
            ticker_header = next(
                sheet.iter_rows(
                    min_row=ticker_row,
                    max_row=ticker_row,
                    values_only=True,
                )
            )
            metric_header = next(
                sheet.iter_rows(
                    min_row=metric_row,
                    max_row=metric_row,
                    values_only=True,
                )
            )
            blocks = _ticker_blocks(
                sheet_name,
                ticker_header,
                metric_header,
                sheet.max_column,
            )
            sheet_blocks[sheet_name] = blocks

            for row_number, row in enumerate(
                sheet.iter_rows(min_row=first_data_row, values_only=True),
                start=first_data_row,
            ):
                date = row[date_column] if len(row) > date_column else None
                if date is None:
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
                            volatility_values[(ticker, date)] = volatility

        output_path.parent.mkdir(parents=True, exist_ok=True)
        output = Workbook(write_only=True)
        merged = output.create_sheet("merged_data")
        merged.append(HEADERS)
        observation_count = 0
        seen_tickers: set[str] = set()
        for (
            sheet_name,
            interlisted,
            _,
            _,
            first_data_row,
            date_column,
        ) in SOURCE_SHEETS:
            sheet = source[sheet_name]
            blocks = sheet_blocks[sheet_name]
            blocks = [
                (ticker, metric_columns)
                for ticker, metric_columns in blocks
                if ticker not in seen_tickers
            ]
            seen_tickers.update(ticker for ticker, _ in blocks)

            for row in sheet.iter_rows(
                min_row=first_data_row,
                values_only=True,
            ):
                date = row[date_column] if len(row) > date_column else None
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


def rename_volatility_headers(input_path: Path) -> int:
    if not input_path.is_file():
        raise FileNotFoundError(f"Input workbook not found: {input_path}")

    workbook = load_workbook(input_path)
    rename_count = 0
    try:
        for sheet in workbook.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value == VOLATILITY_SOURCE_NAME:
                        cell.value = VOLATILITY_METRIC
                        rename_count += 1
        if rename_count:
            workbook.save(input_path)
    finally:
        workbook.close()
    return rename_count


SPREAD_COLUMN = "RELATIVE_BID_ASK_SPREAD"


def _relative_spread(bid: object, ask: object) -> float | None:
    if (
        isinstance(bid, bool)
        or isinstance(ask, bool)
        or not isinstance(bid, Real)
        or not isinstance(ask, Real)
        or not math.isfinite(bid)
        or not math.isfinite(ask)
    ):
        return None

    midpoint = (bid + ask) / 2
    if midpoint == 0:
        return None
    return (ask - bid) / midpoint


def create_project_database(input_path: Path, output_path: Path) -> int:
    if not input_path.is_file():
        raise FileNotFoundError(f"Input workbook not found: {input_path}")
    if input_path.resolve() == output_path.resolve():
        raise ValueError("Input and output workbook paths must be different")

    source = load_workbook(input_path, read_only=True, data_only=True)
    output = Workbook(write_only=True)
    row_count = 0
    try:
        if "merged_data" not in source.sheetnames:
            raise ValueError(f"{input_path.name}: missing 'merged_data' sheet")

        source_sheet = source["merged_data"]
        rows = source_sheet.iter_rows(values_only=True)
        headers = next(rows, None)
        if headers is None:
            raise ValueError(f"{input_path.name}: 'merged_data' sheet is empty")
        header_list = list(headers)
        required = (
            "TICKER",
            "DATES",
            "PX_BID",
            "PX_ASK",
            VOLATILITY_METRIC,
            "INTERLISTED",
        )
        missing = [name for name in required if name not in header_list]
        if missing:
            raise ValueError(
                f"{input_path.name}: missing required columns: {', '.join(missing)}"
            )

        bid_index = header_list.index("PX_BID")
        ask_index = header_list.index("PX_ASK")
        ticker_index = header_list.index("TICKER")
        date_index = header_list.index("DATES")
        interlisted_index = header_list.index("INTERLISTED")
        if SPREAD_COLUMN in header_list:
            raise ValueError(f"{input_path.name}: already contains {SPREAD_COLUMN}")

        interlisted_tickers = {
            row[ticker_index]
            for row in source_sheet.iter_rows(min_row=2, values_only=True)
            if len(row) > interlisted_index
            and str(row[interlisted_index]).strip().lower() == "yes"
        }

        output_sheet = output.create_sheet("project_database")
        output_sheet.append((*header_list, SPREAD_COLUMN))
        seen_observations: set[tuple[object, object]] = set()
        for row in rows:
            values = list(row)
            if len(values) < len(header_list):
                values.extend([None] * (len(header_list) - len(values)))
            ticker = values[ticker_index]
            interlisted = str(values[interlisted_index]).strip().lower()
            if interlisted not in {"yes", "no"}:
                raise ValueError(
                    f"{input_path.name}: invalid INTERLISTED value for {ticker}: "
                    f"{values[interlisted_index]!r}"
                )
            if interlisted == "no" and ticker in interlisted_tickers:
                continue
            observation_key = (ticker, values[date_index])
            if observation_key in seen_observations:
                continue
            seen_observations.add(observation_key)
            values.append(_relative_spread(values[bid_index], values[ask_index]))
            output_sheet.append(values)
            row_count += 1

        output_path.parent.mkdir(parents=True, exist_ok=True)
        output.save(output_path)
    finally:
        source.close()
        output.close()

    return row_count


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--input",
        type=Path,
        default=Path(__file__).with_name("bloomberg_extracted_data.xlsx"),
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).with_name("project_database.xlsx"),
    )
    args = parser.parse_args()

    if args.input.resolve() == args.output.resolve():
        raise ValueError("Input and output workbook paths must be different")

    renamed = rename_volatility_headers(args.input)
    with tempfile.TemporaryDirectory() as temporary_directory:
        merged_path = Path(temporary_directory) / "merged_stock_data.xlsx"
        merged_count = merge_stock_data(args.input, merged_path)
        database_count = create_project_database(merged_path, args.output)

    if renamed:
        print(f"Renamed the volatility header in {renamed} source cells.")
    print(
        f"Created the project database with {database_count:,} observations "
        f"(merged {merged_count:,} ticker/date rows) at {args.output}"
    )


if __name__ == "__main__":
    main()
