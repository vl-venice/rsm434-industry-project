"""Add relative bid-ask spreads to merged_stock_data.xlsx, preserving volatility."""

from __future__ import annotations

import argparse
import math
from numbers import Real
from pathlib import Path

from openpyxl import Workbook, load_workbook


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
            "VOLATILITY",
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
        interlisted_index = header_list.index("INTERLISTED")
        if SPREAD_COLUMN in header_list:
            raise ValueError(
                f"{input_path.name}: already contains {SPREAD_COLUMN}"
            )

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
            observation_key = (ticker, values[header_list.index("DATES")])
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
        default=Path(__file__).with_name("merged_stock_data.xlsx"),
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).with_name("project_database.xlsx"),
    )
    args = parser.parse_args()

    count = create_project_database(args.input, args.output)
    print(f"Saved {count:,} observations to {args.output}")


if __name__ == "__main__":
    main()
