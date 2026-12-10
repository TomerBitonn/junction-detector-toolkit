"""Write the RL Calibration reports as Excel workbooks."""

from datetime import time
from itertools import pairwise
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import TYPE_CHECKING

from xlsxwriter import Workbook
from xlsxwriter.exceptions import XlsxWriterException

from pairing import Pair

if TYPE_CHECKING:
    from stage2 import Stage2Result


def write_pairings_excel(
    output: Path, columns: tuple[str, ...], junction_number: int, pairs: list[Pair]
) -> None:
    if len(pairs) > 1_048_575:
        raise ValueError("There are too many pairings for one Excel worksheet.")

    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as directory:
        temporary_path = Path(directory) / "pairings.xlsx"
        try:
            with Workbook(temporary_path, {"constant_memory": True, "tmpdir": directory}) as workbook:
                sheet = workbook.add_worksheet(f"RL{junction_number}")
                timestamp = workbook.add_format({"num_format": "dd/mm/yyyy hh:mm:ss"})
                hour = workbook.add_format({"num_format": "hh:mm"})
                header = workbook.add_format({"bold": True})
                for column, width in enumerate((18, 12, 24, 24, 11, 17, 18)):
                    sheet.set_column(column, column, width)

                sheet.write_row(0, 0, columns, header)
                sheet.freeze_panes(1, 0)
                if pairs:
                    sheet.autofilter(0, 0, len(pairs), len(columns) - 1)
                for row, pair in enumerate(pairs, start=1):
                    sheet.write(row, 0, pair.junction_number)
                    sheet.write(row, 1, pair.pair_type)
                    sheet.write_datetime(row, 2, pair.log_in, timestamp)
                    sheet.write_datetime(row, 3, pair.log_out, timestamp)
                    sheet.write(row, 4, pair.weekday)
                    sheet.write_datetime(row, 5, time.fromisoformat(pair.rounded_hour), hour)
                    sheet.write(row, 6, pair.elapsed_seconds)
        except XlsxWriterException as error:
            raise ValueError(f"Could not write the Excel pairing report: {error}") from error
        temporary_path.replace(output)


def write_window_analysis_excel(output: Path, result: "Stage2Result") -> None:
    """Write the two Stage 2 matrices below their run settings on one sheet."""
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as directory:
        temporary_path = Path(directory) / "window_analysis.xlsx"
        try:
            with Workbook(temporary_path, {"tmpdir": directory}) as workbook:
                sheet = workbook.add_worksheet("Window Analysis")
                sheet.hide_gridlines(2)
                sheet.set_column(0, 0, 14)
                sheet.set_column(1, len(result.window_sizes), 15)
                sheet.freeze_panes(0, 1)
                title = workbook.add_format({"bold": True, "font_size": 14})
                header = workbook.add_format({"bold": True, "bg_color": "#E2EAF3", "align": "center"})
                count = workbook.add_format({"num_format": "#,##0", "align": "right"})

                options = result.options
                sheet.write(0, 0, "Hourly window analysis", title)
                settings_headers = ("Junction", "Pair type", "First day", "Last day", "Ceiling (s)")
                settings = (
                    result.junction_number,
                    options.pair_type,
                    options.weekday_from,
                    options.weekday_to,
                    options.max_elapsed_seconds,
                )
                sheet.write_row(1, 0, settings_headers, header)
                sheet.write_row(2, 0, settings)

                maximum_cells = tuple(
                    tuple(f"{start}, {trains}" for start, trains in zip(starts, counts, strict=True))
                    for starts, counts in zip(result.window_starts, result.maximums, strict=True)
                )
                difference_columns = tuple(
                    f"{current}\N{MINUS SIGN}{previous}"
                    for previous, current in pairwise(result.window_sizes)
                )
                matrices = (
                    (
                        "Maximum train passages by window (s). First included second, train count",
                        result.window_sizes,
                        maximum_cells,
                    ),
                    ("Increase from previous window size", difference_columns, result.differences),
                )
                row = 4
                for section, columns, values in matrices:
                    sheet.write(row, 0, section, title)
                    sheet.write_row(row + 1, 0, ("Hour", *columns), header)
                    for hour, hourly_values in enumerate(values):
                        sheet.write_row(row + 2 + hour, 0, (hour, *hourly_values), count)
                    row += len(values) + 3
        except XlsxWriterException as error:
            raise ValueError(f"Could not write the Excel window analysis: {error}") from error
        temporary_path.replace(output)
