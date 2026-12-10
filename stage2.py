"""Analyze Stage 1 detector pairings by hour and elapsed-time window."""

import argparse
from collections.abc import Iterable, Iterator
import csv
from dataclasses import dataclass
from itertools import accumulate, pairwise
from pathlib import Path

from pairing import MAX_ELAPSED_SECONDS, Pair
from xlsx_report import write_window_analysis_excel


PAIR_TYPES = ("DL20", "DP20", "DL21", "DP21")
WINDOW_SIZES = tuple(range(18, 31))
HOUR_BY_LABEL = {f"{hour:02d}:00": hour for hour in range(24)}
REQUIRED_COLUMNS = (
    "junction_number",
    "pair_type",
    "weekday",
    "rounded_hour",
    "elapsed_seconds",
)


@dataclass(frozen=True)
class Stage2Options:
    weekday_from: int
    weekday_to: int
    pair_type: str
    max_elapsed_seconds: int = MAX_ELAPSED_SECONDS

    def __post_init__(self) -> None:
        if (
            type(self.weekday_from) is not int
            or type(self.weekday_to) is not int
            or not 1 <= self.weekday_from <= self.weekday_to <= 7
        ):
            raise ValueError("Choose a weekday range in ascending order from 1 to 7.")
        if self.pair_type not in PAIR_TYPES:
            raise ValueError(f"Choose one pair type from {', '.join(PAIR_TYPES)}.")
        if (
            type(self.max_elapsed_seconds) is not int
            or not 1 <= self.max_elapsed_seconds <= MAX_ELAPSED_SECONDS
        ):
            raise ValueError(
                f"The elapsed ceiling must be an integer from 1 to {MAX_ELAPSED_SECONDS}."
            )


@dataclass(frozen=True, slots=True)
class PairingRow:
    junction_number: int
    pair_type: str
    weekday: int
    rounded_hour: str
    elapsed_seconds: int


@dataclass(frozen=True)
class Stage2Result:
    """Store matrix rows in hour order and columns in increasing window order."""

    options: Stage2Options
    junction_number: int | None
    window_sizes: tuple[int, ...]
    maximums: tuple[tuple[int, ...], ...]
    differences: tuple[tuple[int, ...], ...]
    window_starts: tuple[tuple[int, ...], ...]


def _parse_integer(value: str, column: str, line_number: int) -> int:
    try:
        return int(value)
    except ValueError as error:
        raise ValueError(f"Invalid {column} at CSV line {line_number}: {value!r}.") from error


def read_pairing_rows(csv_path: str | Path) -> Iterator[PairingRow]:
    """Read the fields used for analysis from a Stage 1 pairing CSV."""
    with Path(csv_path).open(encoding="utf-8-sig", newline="") as source:
        reader = csv.reader(source, strict=True)
        headers = next(reader, [])
        indexes = []
        for column in REQUIRED_COLUMNS:
            if headers.count(column) != 1:
                raise ValueError(f"The pairing CSV must have exactly one {column!r} column.")
            indexes.append(headers.index(column))

        for row in reader:
            if not row:
                continue
            line_number = reader.line_num
            if len(row) != len(headers):
                raise ValueError(f"Unexpected number of fields at CSV line {line_number}.")
            junction, pair_type, weekday, hour, elapsed = (row[i].strip() for i in indexes)
            weekday_number = _parse_integer(weekday, "weekday", line_number)
            if not 1 <= weekday_number <= 7:
                raise ValueError(f"Weekday at CSV line {line_number} must be from 1 to 7.")
            if pair_type not in PAIR_TYPES:
                raise ValueError(f"Invalid pair_type at CSV line {line_number}: {pair_type!r}.")
            if hour not in HOUR_BY_LABEL:
                raise ValueError(f"Invalid rounded_hour at CSV line {line_number}: {hour!r}.")
            yield PairingRow(
                junction_number=_parse_integer(junction, "junction_number", line_number),
                pair_type=pair_type,
                weekday=weekday_number,
                rounded_hour=hour,
                elapsed_seconds=_parse_integer(elapsed, "elapsed_seconds", line_number),
            )


def analyze_pairs(rows: Iterable[Pair | PairingRow], options: Stage2Options) -> Stage2Result:
    """Find hourly window maxima, choosing the earliest start when counts tie."""
    ceiling = options.max_elapsed_seconds
    counts_by_hour = [[0] * ceiling for _ in HOUR_BY_LABEL]
    junction_number = None
    for row in rows:
        if junction_number is None:
            junction_number = row.junction_number
        elif row.junction_number != junction_number:
            raise ValueError("The pairing input must contain a single junction number.")
        if (
            row.pair_type == options.pair_type
            and options.weekday_from <= row.weekday <= options.weekday_to
            and 1 <= row.elapsed_seconds <= ceiling
        ):
            hour = HOUR_BY_LABEL[row.rounded_hour]
            counts_by_hour[hour][row.elapsed_seconds - 1] += 1

    maximums = []
    differences = []
    window_starts = []
    for counts in counts_by_hour:
        cumulative = list(accumulate(counts, initial=0))
        hourly_maximums = []
        hourly_starts = []
        for width in WINDOW_SIZES:
            span = min(width, ceiling)
            start = max(
                range(ceiling - span + 1),
                key=lambda offset: cumulative[offset + span] - cumulative[offset],
            )
            hourly_starts.append(start + 1)
            hourly_maximums.append(cumulative[start + span] - cumulative[start])
        window_starts.append(tuple(hourly_starts))
        maximums.append(tuple(hourly_maximums))
        differences.append(
            tuple(current - previous for previous, current in pairwise(hourly_maximums))
        )

    return Stage2Result(
        options=options,
        junction_number=junction_number,
        window_sizes=WINDOW_SIZES,
        maximums=tuple(maximums),
        differences=tuple(differences),
        window_starts=tuple(window_starts),
    )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Calculate hourly window maxima from a Stage 1 pairing CSV."
    )
    parser.add_argument("--csv", type=Path, required=True, help="Stage 1 pairing CSV.")
    parser.add_argument("--pair-type", choices=PAIR_TYPES, required=True, help="Pair type to count.")
    parser.add_argument("--weekday-from", type=int, required=True, help="First weekday (Sunday is 1).")
    parser.add_argument("--weekday-to", type=int, required=True, help="Last weekday, inclusive.")
    parser.add_argument(
        "--max-elapsed-seconds", type=int, default=MAX_ELAPSED_SECONDS,
        help=f"Inclusive elapsed ceiling in seconds (default {MAX_ELAPSED_SECONDS}).",
    )
    parser.add_argument(
        "--output", type=Path,
        help="Excel report path. Defaults to a filter-specific filename beside the CSV.",
    )
    args = parser.parse_args(argv)

    try:
        options = Stage2Options(
            args.weekday_from, args.weekday_to, args.pair_type, args.max_elapsed_seconds
        )
        output = args.output or args.csv.with_name(
            f"{args.csv.stem}_stage2_{options.pair_type}"
            f"_days{options.weekday_from}-{options.weekday_to}_max{options.max_elapsed_seconds}s.xlsx"
        )
        if output.suffix.lower() != ".xlsx":
            raise ValueError("The Excel output path must end in .xlsx.")
        if output.resolve() == args.csv.resolve():
            raise ValueError("Choose distinct paths for the pairing CSV and the Excel report.")
        result = analyze_pairs(read_pairing_rows(args.csv), options)
        write_window_analysis_excel(output, result)
    except (OSError, ValueError, csv.Error) as error:
        parser.exit(1, f"Error: {error}\n")

    print(f"Excel -> {output.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
