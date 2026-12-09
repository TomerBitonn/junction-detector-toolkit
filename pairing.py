"""Pair DL and DP events with the first subsequent DS in the same direction."""

from bisect import bisect_right
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime


MAX_ELAPSED_SECONDS = 300


@dataclass(frozen=True)
class DetectorEvent:
    start_time: datetime
    functions: frozenset[str]


@dataclass(frozen=True)
class Pair:
    junction_number: int
    pair_type: str
    log_in: datetime
    log_out: datetime
    weekday: int
    rounded_hour: str
    elapsed_seconds: int


def find_pairs(junction_number: int, events: list[DetectorEvent]) -> list[Pair]:
    ordered_events = sorted(events, key=lambda event: event.start_time)
    ds_times_by_direction: dict[str, list[datetime]] = defaultdict(list)
    for event in ordered_events:
        for name in event.functions:
            if name.startswith("DS"):
                ds_times_by_direction[name[2:]].append(event.start_time)

    pairs: list[Pair] = []
    for event in ordered_events:
        log_in = event.start_time
        for name in sorted(event.functions):
            if not name.startswith(("DL", "DP")):
                continue
            ds_times = ds_times_by_direction[name[2:]]
            index = bisect_right(ds_times, log_in)
            if index == len(ds_times):
                continue
            log_out = ds_times[index]
            elapsed = (log_out - log_in).total_seconds()
            if elapsed > MAX_ELAPSED_SECONDS:
                continue

            pairs.append(
                Pair(
                    junction_number=junction_number,
                    pair_type=name,
                    log_in=log_in,
                    log_out=log_out,
                    weekday=log_in.isoweekday() % 7 + 1,
                    rounded_hour=log_in.strftime("%H:00"),
                    elapsed_seconds=int(elapsed),
                )
            )

    return sorted(dict.fromkeys(pairs), key=lambda pair: pair.log_out)
