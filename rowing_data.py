"""Parse and reconcile supported rowing exports for one competition."""

import csv
import json
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field, replace
from datetime import time, timedelta
from io import BytesIO, StringIO
from pathlib import Path

from openpyxl import load_workbook


STATUSES = {"DNS", "DNF", "DSQ", "DQ", "EXC", "RET"}
OFFICIAL_HEADERS = ("klub", "posádka")


@dataclass(frozen=True)
class Source:
    name: str
    data: bytes


@dataclass(frozen=True)
class Split:
    distance: int
    seconds: float
    pace: float
    rate: int | None = None
    heart_rate: int | None = None


@dataclass
class Entry:
    category: str
    name: str
    club: str
    seconds: float | None
    status: str
    rank: int | None
    source: str
    heat: str = ""
    lane: int | None = None
    distance: int | None = None
    year: int | None = None
    athlete_id: str = ""
    splits: dict[int, Split] = field(default_factory=dict)


@dataclass
class ReportRow:
    result: Entry
    timing: Entry | None
    sportis_check: str
    registry_check: str


@dataclass
class Report:
    rows: list[ReportRow]
    issues: list[tuple[str, str]]
    sources: list[tuple[str, str]]


def normalize(value):
    return " ".join(unicodedata.normalize("NFC", str(value or "")).casefold().split())


def decode(data):
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16")
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("cp1250")


def as_seconds(value):
    if isinstance(value, time):
        return value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1e6
    if isinstance(value, timedelta):
        return value.total_seconds()
    segments = str(value).strip().replace(",", ".").split(":")
    if len(segments) > 3 or any(not re.fullmatch(r"\d+(?:\.\d+)?", part) for part in segments):
        raise ValueError(f"Invalid time {value!r}")
    if any(not part.isdigit() for part in segments[:-1]) or (
        len(segments) > 1 and (float(segments[-1]) >= 60 or len(segments) == 3 and int(segments[1]) >= 60)
    ):
        raise ValueError(f"Invalid time {value!r}")
    return sum(float(part) * 60**index for index, part in enumerate(reversed(segments)))


def rank_and_status(rank, result_time, distance=None):
    status = next((str(value).strip().upper() for value in (rank, result_time)
                   if str(value).strip().upper() in STATUSES), "")
    if status:
        return None, status, None
    number = int(rank) if str(rank or "").strip().isdigit() else None
    seconds = as_seconds(result_time) if result_time not in (None, "") else None
    if seconds == 0 and distance == 0:
        return None, "DNS", None
    if seconds is None or seconds <= 0:
        raise ValueError(f"Missing positive result time for rank {rank!r}")
    return number, "Finished", seconds


def clean_name(name):
    name = str(name or "").strip()
    return "" if normalize(name) in {"", "empty"} else name


def timing_identity(filename, race_name=""):
    stem = Path(filename).stem
    stem = re.sub(r"\s*\(\d+\)$", "", stem)
    stem = re.sub(r"[\s_-]+(?:splits[\s_-]+data|results)$", "", stem, flags=re.I)
    stem = re.sub(r"\s*\(\d+\)$", "", stem).strip()
    label = str(race_name).strip() or stem
    parts = re.fullmatch(r"(.+?)\s+[-–]\s+(R[\w]+)", label, flags=re.I)
    return (parts[1].strip(), parts[2].upper()) if parts else ("", label)


def csv_rows(text):
    return [[cell.strip() for cell in row] for row in csv.reader(StringIO(text))]


def stroke_rate(value):
    """Keep missing or unrecorded stroke rates blank without losing the split."""
    try:
        rate = float(value)
    except (ValueError, TypeError):
        return None
    return int(rate) if rate.is_integer() and rate > 0 else None


def split_text(rows):
    groups = {}
    current = None
    for row in rows:
        if not any(row):
            continue
        if len(row) < 7:
            raise ValueError("Incomplete ErgoRace split row")
        _, name, seconds, distance, pace, rate, heart_rate = row[:7]
        if normalize(name) == "empty" and not seconds:
            current = None
            continue
        if name:
            current = normalize(name)
            if current in groups:
                raise ValueError(f"Ambiguous split blocks for {name}")
            groups[current] = {}
        if current is None:
            raise ValueError("Split data precedes the first participant")
        marker = int(distance)
        if marker <= 0 or marker in groups[current]:
            raise ValueError(f"Invalid or duplicate split marker {marker}")
        groups[current][marker] = Split(marker, as_seconds(seconds), as_seconds(pace),
                                        stroke_rate(rate), int(heart_rate) if heart_rate else None)
    if not groups:
        raise ValueError("No split records found")
    return groups


def parse_timing(source):
    text = decode(source.data)
    if Path(source.name).suffix.lower() == ".json":
        race = json.loads(text)["results"]
        if race.get("race_duration_type") not in (None, "", "distance"):
            raise ValueError("This converter supports distance-based ErgoRace events")
        category, heat = timing_identity(source.name, race.get("race_name", ""))
        entries = []
        for participant in race["participants"]:
            name = clean_name(participant["participant"])
            if not name:
                continue
            distance = int(participant.get("distance") or 0)
            rank, status, seconds = rank_and_status(
                participant.get("place"), participant.get("score") or participant.get("time"), distance)
            intervals = {}
            for split in participant.get("splits") or []:
                marker = int(split["split_running_distance"])
                if marker <= 0 or marker in intervals:
                    raise ValueError(f"Invalid or duplicate split marker for {name}")
                intervals[marker] = Split(marker, int(split["split_time"]) / 10,
                                          as_seconds(split["split_avg_pace"]), stroke_rate(split.get("split_stroke_rate")))
            entries.append(Entry(category, name, str(participant.get("affiliation") or "").strip(),
                                 seconds, status, rank, source.name, heat, participant.get("lane"),
                                 distance or None, splits=intervals))
        start_date = str(race.get("race_start_time", "")).split(" ")[0]
        venue = str(race.get("race_event_site") or "").strip()
        return (category, heat), "ErgoRace JSON", entries, {}, (start_date, venue)

    rows = csv_rows(text)
    category, heat = timing_identity(source.name)
    split_header = next((i for i, row in enumerate(rows) if row[:4] == ["Interval", "Boat", "Time", "Meters"]), None)
    if split_header is not None:
        return (category, heat), "ErgoRace splits TXT", [], split_text(rows[split_header + 1:]), None

    detailed = next((i for i, row in enumerate(rows) if row[:3] == ["Place", "Lane", "Rower Name"]), None)
    summary = next((i for i, row in enumerate(rows) if row[:4] == ["Place", "Time Rowed", "Meters Rowed", "Boat/Team Name"]), None)
    if detailed is None and summary is None:
        raise ValueError("Unrecognized ErgoRace text export")
    entries = []
    first = detailed if detailed is not None else summary
    for row in rows[first + 1:]:
        if not any(row):
            continue
        if detailed is None and row[0] == "Detailed Results":
            break
        if detailed is not None:
            place, lane, name, _, result_time, meters, _, club = row[:8]
        else:
            place, result_time, meters, name, _, club = row[:6]
            lane = ""
        name = clean_name(name)
        if not name:
            continue
        distance = int(meters or 0)
        rank, status, seconds = rank_and_status(place, result_time, distance)
        entries.append(Entry(category, name, club, seconds, status, rank, source.name,
                             heat, int(lane) if lane else None, distance or None))
    return (category, heat), "ErgoRace results TXT", entries, {}, None


def read_results_book(source, sportis=False):
    book = load_workbook(BytesIO(source.data), read_only=True, data_only=True)
    entries = []
    try:
        sheets = [sheet for sheet in book if (normalize(sheet.title) == "sportis") == sportis]
        for sheet in sheets:
            found_header = False
            for values in sheet.iter_rows(values_only=True, max_col=9 if sportis else 6):
                if sportis:
                    club, name, year, result_time, rank, _, _, category, athlete_id = values
                    if not category or not name:
                        continue
                else:
                    club, name, year, athlete_id, result_time, rank = values
                    if not found_header:
                        found_header = tuple(map(normalize, (club, name))) == OFFICIAL_HEADERS
                        continue
                    if not name or (result_time is None and rank is None):
                        continue
                    category = sheet.title
                place, status, seconds = rank_and_status(rank, result_time)
                entries.append(Entry(str(category).strip(), str(name).strip(), str(club or "").strip(),
                                     seconds, status, place, source.name, year=int(year) if year else None,
                                     athlete_id=str(athlete_id or "").strip()))
    finally:
        book.close()
    if not entries:
        raise ValueError("No Sportis records found" if sportis else "No supported official results sections found")
    return entries


def read_registry(source):
    rows = csv.DictReader(StringIO(decode(source.data)), delimiter=";")
    fields = ("[NRČ]", "[Příjmení]", "[Jméno]", "[Zkratka (Klub)]", "[Narozen]")
    if not set(fields).issubset(rows.fieldnames or []):
        raise ValueError("Unrecognized ČVS registry headers")
    registry = defaultdict(list)
    for row in rows:
        athlete_id, last, first, club, born = (str(row.get(field) or "").strip() for field in fields)
        if athlete_id:
            year = re.search(r"\b\d{4}\b", born)
            registry[normalize(athlete_id)].append(
                (normalize(f"{last} {first}"), normalize(club), int(year[0]) if year else None))
    return registry


def same_time(a, b):
    return a == b if a is None or b is None else abs(a - b) < 0.0005


def same_result(a, b):
    return a.status == b.status and same_time(a.seconds, b.seconds)


def entry_key(entry):
    return normalize(entry.category), normalize(entry.name), normalize(entry.club)


def index_by(entries, key):
    index = defaultdict(list)
    for entry in entries:
        index[key(entry)].append(entry)
    return index


def merge_heat(group, issues):
    data = group.get("ErgoRace JSON")
    summary = group.get("ErgoRace results TXT")
    timing = (data or summary or ([], {}, ""))[0]
    split_group = group.get("ErgoRace splits TXT")
    if data and summary:
        def identity(entry):
            return entry.lane, entry_key(entry), entry.status, entry.rank, entry.distance, entry.seconds

        if {identity(entry) for entry in data[0]} != {identity(entry) for entry in summary[0]}:
            issues.append((summary[2], "Results TXT differs from JSON. The report uses JSON timings."))
    if not split_group:
        return timing
    names = index_by(timing, lambda entry: normalize(entry.name))
    for name, intervals in split_group[1].items():
        matches = names[name]
        if len(matches) != 1:
            issues.append((split_group[2], f"Could not uniquely link split block for {name}."))
            continue
        entry = matches[0]
        if not entry.splits:
            entry.splits = intervals
        elif (entry.splits.keys() != intervals.keys() or any(
                not same_time(entry.splits[m].seconds, intervals[m].seconds)
                or not same_time(entry.splits[m].pace, intervals[m].pace)
                for m in entry.splits.keys() & intervals.keys())):
            issues.append((split_group[2], f"Split TXT differs from JSON for {entry.name}. The report uses JSON splits."))
        else:
            for marker, split in entry.splits.items():
                txt_rate = intervals[marker].rate
                if txt_rate is None:
                    continue
                if split.rate is None:
                    entry.splits[marker] = replace(split, rate=txt_rate)
                elif split.rate != txt_rate:
                    issues.append((split_group[2], f"Stroke rate differs for {entry.name} at {marker} m. "
                                   f"Using JSON ({split.rate} spm) over TXT ({txt_rate} spm)."))
    return timing


def compare_sportis(result, by_id, by_name):
    if result.athlete_id:
        matches = by_id.get((normalize(result.category), normalize(result.athlete_id)), [])
    else:
        matches = by_name.get(entry_key(result), [])
    if len(matches) != 1:
        return "Missing" if not matches else "Ambiguous"
    other = matches[0]
    agreed = entry_key(result) == entry_key(other) and result.year == other.year
    return "Matched" if agreed and result.rank == other.rank and same_result(result, other) else "Mismatch"


def compare_registry(result, registry):
    if not result.athlete_id:
        return "No athlete ID"
    matches = registry.get(normalize(result.athlete_id), [])
    if len(matches) != 1:
        return "Missing" if not matches else "Ambiguous"
    name, club, year = matches[0]
    fields = ((name, normalize(result.name), "name"), (club, normalize(result.club), "club"),
              (year, result.year, "birth year"))
    differences = [label for expected, actual, label in fields if expected != actual]
    return "Mismatch in " + ", ".join(differences) if differences else "Matched"


def build_report(timing_sources, official=None, sportis=None, registry=None):
    groups = defaultdict(dict)
    issues, sources = [], []
    meetings = set()
    for source in timing_sources:
        try:
            label, kind, entries, intervals, meeting = parse_timing(source)
        except (ValueError, KeyError, TypeError, IndexError, AttributeError, csv.Error) as exc:
            issues.append((source.name, f"Could not read the file. {exc}"))
            continue
        group = groups[tuple(map(normalize, label))]
        if kind in group:
            raise ValueError(f"Multiple {kind} files for {' / '.join(filter(None, label))}. Upload one export per format and heat.")
        if meeting and any(meeting):
            meetings.add(tuple(map(normalize, meeting)))
        group[kind] = entries, intervals, source.name
        sources.append((source.name, kind))
    if len(meetings) > 1:
        raise ValueError("The ErgoRace JSON files contain different meeting dates or venues. Upload one competition per report.")
    timing = [entry for group in groups.values() for entry in merge_heat(group, issues)]
    timing_index = index_by(timing, entry_key)
    timing_without_category = index_by((entry for entry in timing if not entry.category), lambda entry: entry_key(entry)[1:])
    sportis_entries = read_results_book(sportis, sportis=True) if sportis else []
    registry_entries = read_registry(registry) if registry else {}
    if official:
        results = read_results_book(official)
        sources.append((official.name, "Official category results"))
    else:
        results = sportis_entries or timing
    if sportis:
        sources.append((sportis.name, "Sportis results"))
    if registry:
        sources.append((registry.name, "ČVS athlete registry"))
    if not results:
        raise ValueError("No result records found. Upload a results TXT, an ErgoRace JSON, an official workbook or Sportis XLSX.")
    by_id = index_by(sportis_entries, lambda entry: (normalize(entry.category), normalize(entry.athlete_id)))
    by_name = index_by(sportis_entries, entry_key)
    rows, matched = [], set()
    for result in results:
        label = f"{result.category or result.heat} / {result.name}"
        if results is timing:
            candidate = result
        else:
            key = entry_key(result)
            matches = timing_index[key] if not key[0] else timing_index[key] + timing_without_category[key[1:]]
            exact = [entry for entry in matches if same_result(entry, result)]
            candidate = exact[0] if len(exact) == 1 else None
            if len(exact) > 1 or (matches and not exact):
                issues.append((label, "Ambiguous timing match." if exact else "Finish time or status differs from ErgoRace."))
        if candidate:
            matched.add(id(candidate))
        sportis_check = compare_sportis(result, by_id, by_name) if official and sportis else "Not compared"
        registry_check = compare_registry(result, registry_entries) if registry else "Not uploaded"
        rows.append(ReportRow(result, candidate, sportis_check, registry_check))
    if results is not timing:
        for entry in timing:
            if id(entry) not in matched:
                issues.append((entry.source, f"Unmatched timing record for {entry.category} / {entry.name}."))
    return Report(rows, issues, sources)


def select_category(report, category):
    return [row for row in report.rows if (row.result.category or "Uncategorized") == category]


def format_time(seconds, digits=1):
    if seconds is None:
        return ""
    scale = 10**digits
    minutes, remainder = divmod(round(seconds * scale), 60 * scale)
    return f"{minutes}:{remainder / scale:0{3 + digits}.{digits}f}"
