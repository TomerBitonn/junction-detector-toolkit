"""Write the Stage 1 pairing report as an Excel workbook."""

from datetime import time
from pathlib import Path
from tempfile import TemporaryDirectory

from xlsxwriter import Workbook
from xlsxwriter.exceptions import XlsxWriterException

from pairing import Pair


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
