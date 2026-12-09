"""Build an Excel report of observed DL-to-DL and DS-to-DS time gaps."""

import argparse
from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict
import csv
from dataclasses import dataclass
from datetime import datetime
import json
import os
from pathlib import Path
import re
import shutil
from statistics import fmean, quantiles
import subprocess
import sys
from tempfile import TemporaryDirectory


TIMESTAMP_FORMAT = "%d/%m/%Y %H:%M:%S"
FIVE_MINUTES = 300
TAIL_START = 900
BIN_WIDTH = 60
CDF_STEP = 15
DETECTOR_PATTERN = re.compile(r"(DL|DS)(\d+)")
INPUT_COLUMNS = {
    "plan_junction_number", "detector_name", "SignalName", "StartTime",
    "next_signal_name", "next_start_time", "gap_seconds",
}
PROJECT_DIR = Path(__file__).resolve().parent


@dataclass(frozen=True)
class Gap:
    junction: int
    direction: int
    detector: str
    signal: str
    next_signal: str
    start: datetime
    end: datetime
    seconds: int


def read_gaps(paths: list[Path]) -> list[Gap]:
    gaps: list[Gap] = []
    for path in paths:
        with path.open(encoding="utf-8-sig", newline="") as source:
            reader = csv.DictReader(source, strict=True)
            missing = INPUT_COLUMNS.difference(reader.fieldnames or ())
            if missing:
                raise ValueError(f"{path}: missing columns: {', '.join(sorted(missing))}.")
            for row in reader:
                if None in row or any(row[field] is None for field in INPUT_COLUMNS):
                    raise ValueError(f"{path}: unexpected number of CSV fields at line {reader.line_num}.")
                name = row["detector_name"] or ""
                match = DETECTOR_PATTERN.fullmatch(name)
                if not match or not row["gap_seconds"]:
                    continue
                try:
                    junction = int(row["plan_junction_number"])
                    start = datetime.strptime(row["StartTime"], TIMESTAMP_FORMAT)
                    end = datetime.strptime(row["next_start_time"], TIMESTAMP_FORMAT)
                    seconds = int(row["gap_seconds"])
                    if seconds < 0 or (end - start).total_seconds() != seconds:
                        raise ValueError("gap_seconds must match the two start times")
                except (TypeError, ValueError) as error:
                    raise ValueError(f"{path}: invalid interval at CSV line {reader.line_num}: {error}") from error
                gaps.append(
                    Gap(junction, int(match[2]), name, row["SignalName"],
                        row["next_signal_name"], start, end, seconds)
                )

    return sorted(gaps, key=lambda gap: (gap.junction, gap.start, gap.detector))


def build_distribution_data(gaps: list[Gap]) -> dict:
    if not gaps:
        raise ValueError("No completed DL or DS gaps were found.")

    groups: dict[tuple[int, int], dict[str, list[int]]] = defaultdict(dict)
    for gap in gaps:
        series = groups[(gap.junction, gap.direction)]
        series.setdefault(gap.detector, []).append(gap.seconds)

    summary = []
    charts = []
    tail_bin = TAIL_START // BIN_WIDTH
    for (junction, direction), series in sorted(groups.items()):
        for detector, values in sorted(series.items()):
            values.sort()
            count = len(values)
            cuts = quantiles(values, n=100, method="inclusive") if count > 1 else values * 99
            summary.append([
                junction, direction, detector, count, cuts[49], cuts[24],
                cuts[74], cuts[89], cuts[94], fmean(values),
                bisect_right(values, FIVE_MINUTES) / count,
                (count - bisect_left(values, TAIL_START)) / count,
            ])

        dl = series.get(f"DL{direction}", [])
        ds = series.get(f"DS{direction}", [])
        dl_bins = Counter(min(value // BIN_WIDTH, tail_bin) for value in dl)
        ds_bins = Counter(min(value // BIN_WIDTH, tail_bin) for value in ds)
        histogram = []
        for index in range(tail_bin + 1):
            label = f"{index}–{index + 1}" if index < tail_bin else f"{tail_bin}+"
            histogram.append([
                label, dl_bins[index] / len(dl) if dl else None,
                ds_bins[index] / len(ds) if ds else None,
            ])
        cdf = [
            [threshold / 60,
             bisect_right(dl, threshold) / len(dl) if dl else None,
             bisect_right(ds, threshold) / len(ds) if ds else None]
            for threshold in range(0, TAIL_START + 1, CDF_STEP)
        ]
        charts.append({
            "junction": junction, "direction": direction,
            "histogram": histogram, "cdf": cdf,
        })

    return {
        "period_start": min(gap.start for gap in gaps).strftime(TIMESTAMP_FORMAT),
        "period_end": max(gap.end for gap in gaps).strftime(TIMESTAMP_FORMAT),
        "summary": summary,
        "charts": charts,
        "details": [
            [gap.junction, gap.direction, gap.detector, gap.signal, gap.next_signal,
             gap.start.strftime(TIMESTAMP_FORMAT), gap.end.strftime(TIMESTAMP_FORMAT), gap.seconds]
            for gap in gaps
        ],
    }


def find_node(runtime_dir: Path | None) -> tuple[str, Path | None]:
    if runtime_dir is None:
        roots = [Path(sys.executable).resolve().parent.parent]
        roots.extend(Path(directory).parent.parent for directory in os.get_exec_path()
                     if Path(directory).name.lower() == "bin")
        runtime_dir = next(
            (root for root in roots
             if (root / "node" / "node_modules" / "@oai" / "artifact-tool").is_dir()),
            None,
        )
    if runtime_dir is not None:
        for filename in ("node.exe", "node"):
            node = runtime_dir / "node" / "bin" / filename
            if node.is_file():
                return str(node), runtime_dir
        raise ValueError(f"Node.js was not found in {runtime_dir}.")

    node = shutil.which("node")
    if node is None:
        raise ValueError("Run with the bundled Python or specify --runtime-dir for the Excel exporter.")
    return node, None


def write_distribution_workbook(
    data: dict, output: Path, runtime_dir: Path | None, preview_dir: Path | None
) -> None:
    node, runtime_dir = find_node(runtime_dir)
    if preview_dir is not None:
        preview_dir.mkdir(parents=True, exist_ok=True)
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as directory:
        temporary = Path(directory)
        model_path = temporary / "distribution-data.json"
        workbook_path = temporary / "distribution-report.xlsx"
        model_path.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        subprocess.run(
            [node, str(PROJECT_DIR / "render_gap_distributions.mjs"),
             str(model_path), str(workbook_path), str(runtime_dir or ""), str(preview_dir or "")],
            check=True,
        )
        workbook_path.replace(output)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Summarize detector gaps and export an Excel report.")
    parser.add_argument("inputs", type=Path, nargs="*", help="Detector gap CSVs. Defaults to output/RL*_detector_gaps.csv.")
    parser.add_argument("--output", type=Path, default=PROJECT_DIR / "output" / "gap_distributions.xlsx")
    parser.add_argument("--runtime-dir", type=Path, help="Bundled runtime directory for the Excel exporter.")
    parser.add_argument("--preview-dir", type=Path, help=argparse.SUPPRESS)
    args = parser.parse_args(argv)

    paths = args.inputs or sorted((PROJECT_DIR / "output").glob("RL*_detector_gaps.csv"))
    if not paths:
        parser.error("No detector gap CSVs were supplied or found in output/.")
    resolved = {path.resolve() for path in paths}
    if len(resolved) != len(paths) or args.output.resolve() in resolved:
        parser.error("Choose distinct input and output files.")
    if args.output.suffix.lower() != ".xlsx":
        parser.error("The report output must use the .xlsx extension.")
    try:
        gaps = read_gaps(paths)
        data = build_distribution_data(gaps)
        write_distribution_workbook(data, args.output, args.runtime_dir, args.preview_dir)
    except (OSError, ValueError, csv.Error, subprocess.CalledProcessError) as error:
        parser.exit(1, f"Error: {error}\n")

    print(f"{len(gaps):,} intervals, {len(data['summary'])} detector groups -> {args.output.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
