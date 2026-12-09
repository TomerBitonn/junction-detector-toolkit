"""Read signal mappings and parameters from an RL junction plan."""

from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
import re

import pdfplumber


INPUT_OUTPUT_COLUMNS = ("name", "triggeredby", "triggerdelay", "timetostopline")
PARAMETER_NAMES = ("TL20", "TL21", "TP20", "TP21")
PAIRING_FUNCTIONS = frozenset(
    kind + direction
    for kind in ("DS", "DL", "DP")
    for direction in ("20", "21")
)
JUNCTION_NUMBER = re.compile(
    r"(?<!client )\bjunction number\s*:\s*(?:RL\s*)?(\d+)\b", re.IGNORECASE
)
PHYSICAL_TRIGGER = re.compile(r"D(RL\d+)([a-z][12])")
TRIGGER_CORRECTIONS = {(22, "DL21", "DRL23e2"): "DRL22e2"}


@dataclass(frozen=True)
class InputOutputRow:
    name: str
    triggered_by: str
    trigger_delay: str
    time_to_stop_line: str
    pdf_page: int | None = field(default=None, compare=False)


@dataclass(frozen=True)
class EventMappingRow:
    source_row: InputOutputRow
    effective_triggered_by: str
    signal_name: str


@dataclass
class JunctionPlan:
    junction_number: int
    input_output: list[InputOutputRow]
    parameters: dict[str, dict[str, str]]

    def signal_functions(self) -> dict[str, frozenset[str]]:
        """Map each CSV SignalName to the plan functions it triggers."""
        return signal_functions_from_mapping(self.event_mapping())

    def event_mapping(self) -> list[EventMappingRow]:
        """Build one mapping row for each relevant PDF table row."""
        mapping = []
        for row in self.input_output:
            if row.name not in PAIRING_FUNCTIONS or not row.triggered_by:
                continue

            correction_key = (self.junction_number, row.name, row.triggered_by)
            trigger = TRIGGER_CORRECTIONS.get(correction_key, row.triggered_by)
            match = PHYSICAL_TRIGGER.fullmatch(trigger)
            if match is None:
                raise ValueError(
                    f"Unsupported Triggered By value for {row.name}: {trigger!r}."
                )

            junction, detector = match.groups()
            mapping.append(
                EventMappingRow(row, trigger, f"{junction}__D{detector}_Signal")
            )

        if not mapping:
            raise ValueError("No DS, DL, or DP triggers for moves 20 and 21 were found.")
        return list(dict.fromkeys(mapping))


def signal_functions_from_mapping(
    mapping: list[EventMappingRow],
) -> dict[str, frozenset[str]]:
    functions: dict[str, set[str]] = defaultdict(set)
    for row in mapping:
        functions[row.signal_name].add(row.source_row.name)
    return {signal: frozenset(names) for signal, names in functions.items()}


def read_pdf_plan(pdf_path: str | Path) -> JunctionPlan:
    """Read both report tables, including pages with repeated headers."""
    document_numbers: set[int] = set()
    input_output_numbers: set[int] = set()
    input_output: list[InputOutputRow] = []
    parameters: dict[str, dict[str, str]] = {}

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = " ".join((page.extract_text() or "").split())
            numbers = {int(value) for value in JUNCTION_NUMBER.findall(text)}
            document_numbers.update(numbers)
            folded = text.casefold()
            may_have_io = "triggered" in folded and "trigger delay" in folded
            may_have_parameters = (
                "name" in folded
                and "description" in folded
                and re.search(r"\bp\d+\b", folded) is not None
            )

            if may_have_io or may_have_parameters:
                for table in page.extract_tables():
                    if not table:
                        continue
                    headers = [" ".join((cell or "").split()) for cell in table[0]]
                    columns = {
                        re.sub(r"[^a-z0-9]", "", label.casefold()): index
                        for index, label in enumerate(headers)
                    }
                    if all(key in columns for key in INPUT_OUTPUT_COLUMNS):
                        input_output_numbers.update(numbers)
                        input_output.extend(
                            _read_input_output_rows(table[1:], columns, page.page_number)
                        )
                    elif _is_parameters_table(headers, columns):
                        _add_parameters(parameters, table[1:], headers, columns["name"])
            page.close()

    if not input_output:
        raise ValueError("Could not find the Input/Output Information table in the PDF.")
    numbers = input_output_numbers or document_numbers
    if len(numbers) != 1:
        raise ValueError("Could not determine a single junction number from the PDF.")
    missing = [name for name in PARAMETER_NAMES if name not in parameters]
    if missing:
        raise ValueError(f"Parameters table is missing: {', '.join(missing)}.")

    return JunctionPlan(numbers.pop(), input_output, parameters)


def _read_input_output_rows(
    rows: list[list[str | None]], columns: dict[str, int], pdf_page: int
) -> list[InputOutputRow]:
    result = []
    name_column, trigger_column, delay_column, stop_line_column = (
        columns[key] for key in INPUT_OUTPUT_COLUMNS
    )
    for row in rows:
        # A code can wrap inside a cell in the PDF.
        name = "".join((row[name_column] or "").split())
        if name:
            result.append(
                InputOutputRow(
                    name=name,
                    triggered_by="".join((row[trigger_column] or "").split()),
                    trigger_delay=" ".join((row[delay_column] or "").split()),
                    time_to_stop_line=" ".join((row[stop_line_column] or "").split()),
                    pdf_page=pdf_page,
                )
            )
    return result


def _is_parameters_table(headers: list[str], columns: dict[str, int]) -> bool:
    # The numbered annex tables use a '#' column and repeat parameter names.
    return (
        "#" not in headers
        and {"name", "description"} <= columns.keys()
        and any(re.fullmatch(r"p\d+", key) for key in columns)
    )


def _add_parameters(
    parameters: dict[str, dict[str, str]],
    rows: list[list[str | None]],
    headers: list[str],
    name_column: int,
) -> None:
    for row in rows:
        name = (row[name_column] or "").strip()
        if name in PARAMETER_NAMES:
            values = dict(zip(headers, (" ".join((cell or "").split()) for cell in row)))
            if name in parameters and parameters[name] != values:
                raise ValueError(f"The PDF contains conflicting parameter rows for {name}.")
            parameters[name] = values
