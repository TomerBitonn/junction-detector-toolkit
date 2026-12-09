"""Run the first RL Calibration stage from Python or the command line."""

import argparse
from collections.abc import Iterable, Iterator
from contextlib import ExitStack
import csv
from dataclasses import dataclass
from datetime import datetime
from heapq import merge
from operator import itemgetter
from pathlib import Path
from tempfile import NamedTemporaryFile, TemporaryDirectory

from pairing import DetectorEvent, Pair, find_pairs
from pdf_plan import (
    EventMappingRow,
    JunctionPlan,
    read_pdf_plan,
    signal_functions_from_mapping,
)
from xlsx_report import write_pairings_excel


TIMESTAMP_FORMAT = "%d/%m/%Y %H:%M:%S"
SORT_CHUNK_ROWS = 100_000
OUTPUT_COLUMNS = (
    "junction_number",
    "pair_type",
    "log_in",
    "log_out",
    "weekday",
    "rounded_hour",
    "elapsed_seconds",
)
MAPPING_COLUMNS = (
    "junction_number",
    "PDF Page",
    "Name",
    "Triggered By",
    "Trigger Delay",
    "Time to Stop-Line",
    "Effective Triggered By",
    "SignalName",
)


@dataclass
class Stage1Result:
    plan: JunctionPlan
    pairs: list[Pair]


def run_stage1(pdf_path: str | Path, csv_path: str | Path) -> Stage1Result:
    """Extract the junction plan and return its pairs sorted by log_out."""
    plan = read_pdf_plan(pdf_path)
    mapping = plan.event_mapping()
    with TemporaryDirectory() as directory:
        sorted_csv = Path(directory) / "sorted_events.csv"
        sort_event_csv(Path(csv_path), sorted_csv)
        return _pair_from_mapping(plan, mapping, sorted_csv)


def _pair_from_mapping(
    plan: JunctionPlan, mapping: list[EventMappingRow], csv_path: Path
) -> Stage1Result:
    events = _read_events(csv_path, signal_functions_from_mapping(mapping))
    return Stage1Result(plan, find_pairs(plan.junction_number, events))


def _event_headers(reader: Iterator[list[str]]) -> list[str]:
    headers = next(reader, [])
    for field in ("SignalName", "StartTime"):
        if headers.count(field) != 1:
            raise ValueError(f"The CSV must have exactly one {field!r} column.")
    return headers


def _parse_start_time(value: str, line_number: int) -> datetime:
    timestamp = value.strip()
    timestamp_format = TIMESTAMP_FORMAT
    if timestamp[4:5] == "-":
        timestamp_format = "%Y-%m-%d %H:%M:%S"
        if "." in timestamp:
            timestamp_format += ".%f"
    try:
        return datetime.strptime(timestamp, timestamp_format)
    except ValueError as error:
        raise ValueError(f"Invalid StartTime at CSV line {line_number}: {value!r}.") from error


def sort_event_csv(csv_path: Path, output_path: Path) -> None:
    """Sort all CSV records by StartTime in bounded chunks, preserving ties."""
    if csv_path.resolve() == output_path.resolve():
        raise ValueError("Choose a sorted CSV path different from the input CSV.")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output_path.parent) as directory:
        chunk_paths = []
        chunk: list[tuple[str, list[str]]] = []
        with csv_path.open(encoding="utf-8-sig", newline="") as source:
            reader = csv.reader(source, strict=True)
            headers = _event_headers(reader)
            time_index = headers.index("StartTime")
            for row in reader:
                if not row:
                    continue
                if len(row) != len(headers):
                    raise ValueError(f"Unexpected number of fields at CSV line {reader.line_num}.")
                start = _parse_start_time(row[time_index], reader.line_num)
                chunk.append((start.isoformat(timespec="microseconds"), row))
                if len(chunk) == SORT_CHUNK_ROWS:
                    path = Path(directory) / f"{len(chunk_paths)}.csv"
                    _write_sorted_chunk(path, chunk)
                    chunk_paths.append(path)
                    chunk.clear()
        if chunk:
            path = Path(directory) / f"{len(chunk_paths)}.csv"
            _write_sorted_chunk(path, chunk)
            chunk_paths.append(path)

        with ExitStack() as stack:
            readers = [
                csv.reader(stack.enter_context(path.open(encoding="utf-8", newline="")))
                for path in chunk_paths
            ]
            ordered = merge(*readers, key=itemgetter(0))
            _write_csv(output_path, tuple(headers), (tuple(row[1:]) for row in ordered))


def _write_sorted_chunk(path: Path, chunk: list[tuple[str, list[str]]]) -> None:
    chunk.sort(key=itemgetter(0))
    with path.open("w", encoding="utf-8", newline="") as file:
        csv.writer(file).writerows((key, *row) for key, row in chunk)


def _read_events(
    csv_path: Path, signal_functions: dict[str, frozenset[str]]
) -> list[DetectorEvent]:
    events = []
    with csv_path.open(encoding="utf-8-sig", newline="") as source:
        reader = csv.reader(source, strict=True)
        headers = _event_headers(reader)
        signal_index = headers.index("SignalName")
        time_index = headers.index("StartTime")
        for row in reader:
            if not row:
                continue
            if len(row) != len(headers):
                raise ValueError(f"Unexpected number of fields at CSV line {reader.line_num}.")
            functions = signal_functions.get(row[signal_index].strip())
            if functions:
                start = _parse_start_time(row[time_index], reader.line_num)
                events.append(DetectorEvent(start, functions))
    return events


def write_pairs(output_path: Path, pairs: list[Pair]) -> None:
    """Write the seven output columns."""
    rows = (
        (
            pair.junction_number,
            pair.pair_type,
            pair.log_in.strftime(TIMESTAMP_FORMAT),
            pair.log_out.strftime(TIMESTAMP_FORMAT),
            pair.weekday,
            pair.rounded_hour,
            pair.elapsed_seconds,
        )
        for pair in pairs
    )
    _write_csv(output_path, OUTPUT_COLUMNS, rows)


def write_event_mapping(
    output_path: Path, plan: JunctionPlan, mapping: list[EventMappingRow]
) -> None:
    rows = (
        (
            plan.junction_number,
            row.source_row.pdf_page,
            row.source_row.name,
            row.source_row.triggered_by,
            row.source_row.trigger_delay,
            row.source_row.time_to_stop_line,
            row.effective_triggered_by,
            row.signal_name,
        )
        for row in mapping
    )
    _write_csv(output_path, MAPPING_COLUMNS, rows)


def _write_csv(
    output_path: Path,
    columns: tuple[str, ...],
    rows: Iterable[tuple[int | str | None, ...]],
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = None
    try:
        with NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            newline="",
            dir=output_path.parent,
            delete=False,
        ) as file:
            temporary_path = Path(file.name)
            writer = csv.writer(file)
            writer.writerow(columns)
            writer.writerows(rows)
        temporary_path.replace(output_path)
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Extract the PDF event mapping and build pairings.")
    parser.add_argument("--pdf", type=Path, required=True, help="Junction plan PDF.")
    parser.add_argument("--csv", type=Path, required=True, help="CSV event log.")
    parser.add_argument(
        "--output", type=Path,
        help="Pairing CSV path. The Excel workbook is written beside it with the same name stem.",
    )
    parser.add_argument(
        "--sorted-csv", type=Path,
        help="Sorted event log path. Defaults to <input-stem>_sorted.csv beside the pairings.",
    )
    args = parser.parse_args(argv)

    try:
        plan = read_pdf_plan(args.pdf)
        mapping = plan.event_mapping()
        output = args.output or Path("output") / f"RL{plan.junction_number}_pairings.csv"
        excel_output = output.with_suffix(".xlsx")
        mapping_path = output.with_name(f"RL{plan.junction_number}_event_mapping.csv")
        sorted_csv = args.sorted_csv or output.with_name(f"{args.csv.stem}_sorted.csv")
        destinations = {output.resolve(), excel_output.resolve(), mapping_path.resolve(), sorted_csv.resolve()}
        if len(destinations) != 4 or destinations & {args.pdf.resolve(), args.csv.resolve()}:
            raise ValueError("Choose distinct paths for the inputs and generated files.")
        write_event_mapping(mapping_path, plan, mapping)
        sort_event_csv(args.csv, sorted_csv)
        result = _pair_from_mapping(plan, mapping, sorted_csv)
        write_pairs(output, result.pairs)
        write_pairings_excel(excel_output, OUTPUT_COLUMNS, plan.junction_number, result.pairs)
    except (OSError, ValueError, csv.Error) as error:
        parser.exit(1, f"Error: {error}\n")

    print(f"Event mapping -> {mapping_path.resolve()}")
    print(f"Sorted events -> {sorted_csv.resolve()}")
    print(f"RL{result.plan.junction_number}: {len(result.pairs):,} pairings -> {output.resolve()}")
    print(f"Excel -> {excel_output.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
