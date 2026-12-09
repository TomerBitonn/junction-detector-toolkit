"""Report gaps between consecutive DL and DS events from a sorted CSV."""

import argparse
import csv
from datetime import datetime
from pathlib import Path

from pdf_plan import read_pdf_plan
from stage1 import _event_headers, _parse_start_time, _write_csv


REPORT_PREFIX = ("plan_junction_number", "detector_name")
REPORT_SUFFIX = ("next_signal_name", "next_start_time", "gap_seconds")


def write_detector_gap_report(
    pdf_path: Path, sorted_csv_path: Path, output_path: Path | None = None
) -> tuple[Path, int]:
    """Export mapped events, with the next occurrence for each DL/DS name."""
    plan = read_pdf_plan(pdf_path)
    functions_by_signal = plan.signal_functions()
    destination = output_path or Path("output") / f"RL{plan.junction_number}_detector_gaps.csv"
    if destination.resolve() in {pdf_path.resolve(), sorted_csv_path.resolve()}:
        raise ValueError("Choose a report path different from the input files.")

    events: list[tuple[str, datetime, list[str]]] = []
    with sorted_csv_path.open(newline="", encoding="utf-8-sig") as source:
        reader = csv.reader(source, strict=True)
        headers = _event_headers(reader)
        if set(headers).intersection((*REPORT_PREFIX, *REPORT_SUFFIX)):
            raise ValueError("The input CSV already contains detector gap report columns.")
        signal_index = headers.index("SignalName")
        time_index = headers.index("StartTime")
        previous_start = None

        for row in reader:
            if not row:
                continue
            if len(row) != len(headers):
                raise ValueError(f"Unexpected number of fields at CSV line {reader.line_num}.")
            start = _parse_start_time(row[time_index], reader.line_num)
            if previous_start is not None and start < previous_start:
                raise ValueError(f"Expected ascending StartTime at CSV line {reader.line_num}.")
            previous_start = start
            for name in sorted(functions_by_signal.get(row[signal_index].strip(), ())):
                events.append((name, start, row))

    next_by_name: dict[str, tuple[datetime, list[str]]] = {}
    report = []
    for name, start, row in reversed(events):
        next_signal = next_start = gap = None
        if name.startswith(("DL", "DS")):
            following = next_by_name.get(name)
            if following is not None:
                following_start, following_row = following
                next_signal = following_row[signal_index]
                next_start = following_row[time_index]
                gap = int((following_start - start).total_seconds())
            next_by_name[name] = (start, row)
        report.append((plan.junction_number, name, *row, next_signal, next_start, gap))

    _write_csv(destination, (*REPORT_PREFIX, *headers, *REPORT_SUFFIX), reversed(report))
    return destination, len(report)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Report consecutive detector times from a sorted event log.")
    parser.add_argument("--pdf", type=Path, required=True, help="Junction plan PDF.")
    parser.add_argument("--csv", type=Path, required=True, help="Event log sorted by StartTime.")
    parser.add_argument("--output", type=Path, help="Report path. Defaults to output/RL<n>_detector_gaps.csv.")
    args = parser.parse_args(argv)

    try:
        path, count = write_detector_gap_report(args.pdf, args.csv, args.output)
    except (OSError, ValueError, csv.Error) as error:
        parser.exit(1, f"Error: {error}\n")

    print(f"{count:,} detector rows -> {path.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
