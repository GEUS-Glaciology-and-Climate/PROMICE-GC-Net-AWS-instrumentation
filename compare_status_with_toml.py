"""
Compares humidity-instrument records in stations/*.toml against the field-visit
records in resources/Station and Instrument Status.xlsx ("Station Status" sheet),
and interactively offers to correct the TOML files where the two disagree.

Read-only with respect to the Excel workbook: it is only ever loaded, never saved.
The TOML files are only written when the user explicitly confirms a specific change.

How the comparison works
-------------------------
The Excel sheet does not record "a hygrometer was replaced on this visit" directly.
Instead, for a handful of humidity-sensor columns (Rotronic Installed, Lufft Upper,
Lufft Lower, Vaisla Upper Installed, Vaisla Lower Installed) each visit row shows the
INSTALL YEAR of whatever sensor is currently mounted in that slot -- the value is
carried forward unchanged on visits where nothing was swapped, and changes only on
the visit where a new sensor went in. So a "hygrometer change event" is inferred by
walking each station's visits in date order and looking for the value in a slot
changing. Two slots that pick up the same brand on the same visit date (e.g. a Lufft
installed both "Upper" and "Lower" in one visit) are merged into a single event,
since the TOML records one instrument per station, not one per upper/lower slot.

Vaisala takes priority over Lufft: once a station has a Vaisala sensor installed
(upper or lower), a later year appearing in that station's Lufft column does not mean
a new humidity instrument went in -- Lufft is not being used for RH there anymore.
Such Lufft values are ignored (with a note printed) rather than turned into events.

Visits are grouped by the "Station Name" column, not "Site". "Site" is a coarser
physical-location grouping that pools together distinct logger generations (e.g. the
old "KPC_L" hardware and its "KPC_L-v3" replacement both have Site "KPC_L"), which
would wrongly merge separate instrument histories. "Station Name" is the actual
per-logger identity and lines up (modulo minor spelling/formatting differences) with
what the TOML files call a sensor's `station_id`.

Because a TOML station code (e.g. "NUK", "THU") often corresponds to several distinct
Excel "Station Name" values (e.g. NUK_L-v2/NUK_L-v3/NUK_U-v2/NUK_U-v3), and some naming
differs outright (DY2 vs DYE2, JAR vs JR1, KPC_Lv3 vs KPC_L-v3, ...), this mapping is
not guessed silently -- see station_name_mapping.csv below.

Some TOML files (KPC, SCO, SWC, TAS, THU, ZAC, ZAK) split their sensors across several
physical sub-stations using a per-sensor `station_id` field (e.g. "KPC_L" vs "KPC_U")
instead of one station per file. Where present, `station_id` -- not the TOML filename --
is what gets mapped to an Excel Station Name, and each such sub-station is matched and
reported on separately. Files without `station_id` (the majority) are matched as a
single unit keyed by the filename.

station_name_mapping.csv
-------------------------
A small hand-confirmable lookup table (TomlStation, ExcelStationName, Confirmed), in
the same spirit as maintenance_sheets_classification.csv elsewhere in this repo: the
script proposes candidates, the user confirms once, and the answer is cached there for
future runs. A TOML code is only auto-confirmed against an identically-named Excel
Station Name when that name has no "siblings" sharing its prefix (e.g. "SUM" auto-maps
to Excel "SUM" if nothing else starts with "SUM"; "CEN" does NOT auto-map because
"CEN2" and "CEN-THM" also start with "CEN" and one of them, not "CEN" itself, is
probably the actual AWS carrying the humidity sensor) -- otherwise you're asked.
Edit this file by hand at any time to fix a wrong mapping.

Usage
-----
    python compare_status_with_toml.py [--station CODE] [--report-only] [--verbose]
                                        [--tolerance-days N]

Run with --report-only first to see the full comparison with no prompts.
"""

from __future__ import annotations

import argparse
import csv
import difflib
import sys
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Optional

try:
    import openpyxl
except ImportError:
    sys.exit("Missing dependency 'openpyxl'. Install it with: pip install openpyxl")

try:
    import tomlkit
except ImportError:
    sys.exit("Missing dependency 'tomlkit'. Install it with: pip install tomlkit")

REPO_ROOT = Path(__file__).resolve().parent
DEFAULT_XLSX = REPO_ROOT / "resources" / "Station and Instrument Status.xlsx"
DEFAULT_STATIONS_DIR = REPO_ROOT / "stations"
DEFAULT_MAPPING_FILE = REPO_ROOT / "station_name_mapping.csv"
STATUS_SHEET_NAME = "Station Status"
HEADER_ROW = 2
DATA_START_ROW = 3

# (internal slot key, exact Excel column header, sensor brand it represents)
HUMIDITY_SLOTS = [
    ("rotronic", "Rotronic Installed", "Rotronic"),
    ("lufft_upper", "Lufft Upper", "Lufft"),
    ("lufft_lower", "Lufft Lower", "Lufft"),
    ("vaisala_upper", "Vaisla Upper Installed", "Vaisala"),
    ("vaisala_lower", "Vaisla Lower Installed", "Vaisala"),
]
NA_TOKENS = {"NA", "N/A", ""}
MAPPING_FIELDS = ["TomlStation", "ExcelStationName", "Confirmed"]


# --------------------------------------------------------------------------- #
# Excel side
# --------------------------------------------------------------------------- #

@dataclass
class Visit:
    station_name: str
    visit_date: date
    visit_type: str
    record_status: str
    slot_values: dict


@dataclass
class Event:
    id: int
    station_name: str
    brand: str
    slots: list
    event_date: date
    visit_type: str
    first_observed: bool


def parse_excel_date(value) -> Optional[date]:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        text = value.strip()
        try:
            return date.fromisoformat(text)
        except ValueError:
            return None
    return None


def load_visits(xlsx_path: Path) -> list:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    if STATUS_SHEET_NAME not in wb.sheetnames:
        sys.exit(f"Sheet '{STATUS_SHEET_NAME}' not found in {xlsx_path}")
    ws = wb[STATUS_SHEET_NAME]

    header = {}
    for cell in ws[HEADER_ROW]:
        if cell.value:
            header[str(cell.value).strip()] = cell.column

    required = ["Station Name", "Visited", "Visit Type"] + [h for _, h, _ in HUMIDITY_SLOTS]
    missing = [h for h in required if h not in header]
    if missing:
        sys.exit(
            f"Expected column(s) not found in '{STATUS_SHEET_NAME}' header row {HEADER_ROW}: "
            f"{missing}. The sheet layout may have changed; update HUMIDITY_SLOTS / header names."
        )

    def cell_text(row, name):
        v = ws.cell(row=row, column=header[name]).value
        return "" if v is None else str(v).strip()

    visits = []
    for row in range(DATA_START_ROW, ws.max_row + 1):
        station_name = cell_text(row, "Station Name")
        if not station_name:
            continue
        visit_date = parse_excel_date(ws.cell(row=row, column=header["Visited"]).value)
        if visit_date is None:
            continue
        slot_values = {slot_key: cell_text(row, header_name) for slot_key, header_name, _ in HUMIDITY_SLOTS}
        visits.append(
            Visit(
                station_name=station_name,
                visit_date=visit_date,
                visit_type=cell_text(row, "Visit Type"),
                record_status=cell_text(row, "Record Status") if "Record Status" in header else "",
                slot_values=slot_values,
            )
        )
    return visits


def build_events(visits: list) -> tuple:
    by_name = defaultdict(list)
    for v in visits:
        by_name[v.station_name].append(v)

    # First pass: per (slot) value-change events.
    raw_events = []
    suppressed_notes = []
    for station_name, name_visits in by_name.items():
        name_visits.sort(key=lambda v: v.visit_date)

        # Vaisala takes priority over Lufft: once a station has a Vaisala sensor
        # installed (upper or lower), Lufft is no longer the humidity instrument
        # there even if the Lufft column later picks up a new year -- that column
        # is tracking hardware that isn't being used for RH anymore. So Lufft slot
        # values from that date onward are ignored for event purposes.
        vaisala_onset = None
        for v in name_visits:
            if v.slot_values.get("vaisala_upper") or v.slot_values.get("vaisala_lower"):
                vaisala_onset = v.visit_date
                break

        for slot_key, _header_name, brand in HUMIDITY_SLOTS:
            prev_value = None
            for v in name_visits:
                if brand == "Lufft" and vaisala_onset is not None and v.visit_date >= vaisala_onset:
                    if v.slot_values.get(slot_key):
                        suppressed_notes.append(
                            f"{station_name}: ignoring {slot_key}={v.slot_values[slot_key]!r} on "
                            f"{v.visit_date} -- Vaisala present since {vaisala_onset}"
                        )
                    continue
                value = v.slot_values.get(slot_key, "")
                if not value:
                    continue
                if value != prev_value:
                    raw_events.append(
                        {
                            "station_name": station_name,
                            "slot": slot_key,
                            "brand": brand,
                            "date": v.visit_date,
                            "visit_type": v.visit_type,
                            "first_observed": prev_value is None,
                        }
                    )
                prev_value = value

    # Second pass: merge same-name/date/brand slot events (e.g. Lufft Upper + Lufft
    # Lower installed on the same visit) into one event, since a TOML sensor record
    # doesn't distinguish upper/lower.
    merged = {}
    for e in raw_events:
        key = (e["station_name"], e["date"], e["brand"])
        if key not in merged:
            merged[key] = Event(
                id=-1,
                station_name=e["station_name"],
                brand=e["brand"],
                slots=[e["slot"]],
                event_date=e["date"],
                visit_type=e["visit_type"],
                first_observed=e["first_observed"],
            )
        else:
            merged[key].slots.append(e["slot"])
            merged[key].first_observed = merged[key].first_observed and e["first_observed"]

    events = sorted(merged.values(), key=lambda e: (e.station_name, e.event_date))
    for i, e in enumerate(events):
        e.id = i
    return events, suppressed_notes


# --------------------------------------------------------------------------- #
# Station <-> Excel "Station Name" mapping (interactive, cached to CSV)
# --------------------------------------------------------------------------- #

def load_mapping(path: Path) -> list:
    if not path.exists():
        return []
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def save_mapping(path: Path, rows: list) -> None:
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=MAPPING_FIELDS)
        writer.writeheader()
        writer.writerows(rows)


def has_ambiguous_siblings(code: str, names: list) -> bool:
    """True if some OTHER Excel Station Name starts with `code`, e.g. code="CEN" and
    names include "CEN2"/"CEN-THM" -- in that case an exact-string match to "CEN"
    itself is not safe to auto-confirm, since a sibling may be the real RH-bearing
    logger."""
    code_u = code.upper()
    return any(n.upper() != code_u and n.upper().startswith(code_u) for n in names)


def resolve_names_for_station(
    station_code: str,
    xlsx_names: list,
    mapping_rows: list,
    mapping_path: Path,
    interactive: bool,
) -> list:
    existing = [r for r in mapping_rows if r["TomlStation"] == station_code]
    confirmed = [r["ExcelStationName"] for r in existing if r["Confirmed"] == "Y"]
    if confirmed:
        return confirmed

    declined = {r["ExcelStationName"] for r in existing if r["Confirmed"] == "N"}

    if (
        station_code in xlsx_names
        and station_code not in declined
        and not has_ambiguous_siblings(station_code, xlsx_names)
    ):
        mapping_rows.append({"TomlStation": station_code, "ExcelStationName": station_code, "Confirmed": "Y"})
        save_mapping(mapping_path, mapping_rows)
        return [station_code]

    if not interactive:
        return []

    def similarity(a: str, b: str) -> float:
        return difflib.SequenceMatcher(None, a.upper(), b.upper()).ratio()

    candidates = [n for n in xlsx_names if n not in declined]
    candidates.sort(key=lambda n: similarity(station_code, n), reverse=True)
    candidates = candidates[:8]

    if not candidates:
        print(f"\nNo remaining candidate Excel 'Station Name' values for TOML station '{station_code}'. Skipping.")
        return []

    print(f"\nNo confirmed Excel 'Station Name' mapping for TOML station '{station_code}'.")
    print("Closest Excel Station Name values (pick one or more, e.g. across hardware generations):")
    for i, c in enumerate(candidates, 1):
        print(f"  {i}. {c}")
    print("  0. none of these")
    raw = input("Select number(s), comma-separated, or 0: ").strip()

    chosen = []
    if raw and raw != "0":
        for token in raw.split(","):
            token = token.strip()
            if token.isdigit() and 1 <= int(token) <= len(candidates):
                chosen.append(candidates[int(token) - 1])

    for c in candidates:
        mapping_rows.append(
            {"TomlStation": station_code, "ExcelStationName": c, "Confirmed": "Y" if c in chosen else "N"}
        )
    save_mapping(mapping_path, mapping_rows)
    return chosen


# --------------------------------------------------------------------------- #
# TOML side
# --------------------------------------------------------------------------- #

def parse_toml_date(value: str) -> Optional[date]:
    text = (value or "").strip()
    if text.upper() in NA_TOKENS:
        return None
    try:
        return date.fromisoformat(text)
    except ValueError:
        return None


def confidence_key(sensor) -> str:
    if "date_confidence" in sensor:
        return "date_confidence"
    return "parsing_confidence"


def find_candidates(sensor_date: date, events: list, used_ids: set) -> list:
    """All not-yet-used events for this sensor's group, closest date first. Every
    event is returned regardless of how far off it is -- a distant match is still
    reported (as a DISCREPANCY, with its actual date gap) rather than silently
    treated as "nothing found", since a distant event is exactly the kind of thing
    worth a human's judgment."""
    candidates = [(abs((e.event_date - sensor_date).days), e) for e in events if e.id not in used_ids]
    candidates.sort(key=lambda x: x[0])
    return candidates


def set_with_note(table, key: str, value: str, note: str) -> None:
    table[key] = value
    try:
        table[key].comment(note)
    except Exception:
        pass  # tomlkit trivia API can vary by version; the value update itself is what matters.


def prompt_yes_no(question: str) -> bool:
    answer = input(f"{question} [y/N]: ").strip().lower()
    return answer == "y"


def effective_station_code(toml_stem: str, sensor) -> str:
    """A sensor's own `station_id` (used by files that split into upper/lower/etc.
    sub-stations, e.g. KPC_L vs KPC_U) takes precedence over the TOML filename."""
    station_id = sensor.get("station_id")
    return str(station_id).strip() if station_id else toml_stem


def insert_sensor(doc, after_sensor, new_sensor) -> None:
    aot = doc["sensor"]
    if after_sensor is not None:
        for i, existing in enumerate(aot):
            if existing is after_sensor:
                try:
                    aot.insert(i + 1, new_sensor)
                    return
                except Exception:
                    break  # older tomlkit without AoT.insert() -- fall back to append
    aot.append(new_sensor)


def process_group(
    doc,
    code: str,
    group_sensors: list,
    group_events: list,
    used_event_ids: set,
    tolerance_days: int,
    interactive: bool,
    verbose: bool,
    file_uses_station_id: bool,
) -> bool:
    dirty = False
    today_note = date.today().isoformat()

    if not group_events:
        print(f"  [{code}] (no Excel visit events matched -- mapping unresolved or no humidity data)")

    for sensor in group_sensors:
        name = sensor.get("name", "?")
        inst_date = parse_toml_date(sensor.get("installation_date", ""))
        toml_brand = str(sensor.get("instrument_type", "NA")).strip()

        if inst_date is None:
            print(f"  [{code}] {name}: installation_date is NA/unparseable -- skipped")
            continue

        candidates = find_candidates(inst_date, group_events, used_event_ids)
        if not candidates:
            print(f"  [{code}] {name}: installation_date={inst_date} type={toml_brand} -> no matching Excel event found")
            continue

        delta, event = candidates[0]
        used_event_ids.add(event.id)
        brand_matches = event.brand.upper() == toml_brand.upper()
        date_matches = delta <= tolerance_days
        note_suffix = " (first Excel record for this station -- may predate the visit)" if event.first_observed else ""

        if brand_matches and date_matches:
            if verbose:
                print(
                    f"  [{code}] {name}: OK -- matches Excel visit {event.event_date} at {event.station_name} "
                    f"({event.brand}, {'/'.join(event.slots)}), {delta} day(s) off{note_suffix}"
                )
            continue

        print(f"  [{code}] {name}: DISCREPANCY")
        print(f"    TOML:  installation_date={inst_date}  instrument_type={toml_brand}")
        print(
            f"    Excel: visit {event.event_date} at {event.station_name}  "
            f"instrument={event.brand} ({'/'.join(event.slots)})  visit_type={event.visit_type}{note_suffix}"
        )

        if not interactive:
            continue

        if not date_matches:
            if prompt_yes_no(f"    Update installation_date {inst_date} -> {event.event_date}?"):
                set_with_note(
                    sensor,
                    "installation_date",
                    event.event_date.isoformat(),
                    f"date corrected from {inst_date} per Station and Instrument Status.xlsx "
                    f"({event.station_name} visit, {today_note})",
                )
                sensor[confidence_key(sensor)] = (
                    f"corrected from Station and Instrument Status.xlsx ({event.station_name} visit "
                    f"{event.event_date}) on {today_note}"
                )
                dirty = True

        if not brand_matches:
            if prompt_yes_no(f"    Update instrument_type {toml_brand!r} -> {event.brand!r}?"):
                set_with_note(
                    sensor,
                    "instrument_type",
                    event.brand,
                    f"type corrected from '{toml_brand}' per Station and Instrument Status.xlsx "
                    f"({event.station_name} visit, {today_note})",
                )
                dirty = True

    # Events for this group with no matching TOML sensor at all.
    unmatched = [e for e in group_events if e.id not in used_event_ids]
    if unmatched:
        print(f"  [{code}] Excel events with no corresponding TOML sensor record:")
        for event in sorted(unmatched, key=lambda e: e.event_date):
            print(
                f"    {event.event_date} at {event.station_name}: {event.brand} ({'/'.join(event.slots)}), "
                f"visit_type={event.visit_type}"
            )
            if not interactive:
                continue
            if not prompt_yes_no("    Append a new [[sensor]] entry for this event?"):
                continue

            new_name = f"instrument_{len(list(doc['sensor'])) + 1}"
            new_sensor = tomlkit.table()
            new_sensor["name"] = new_name
            if file_uses_station_id:
                new_sensor["station_id"] = code
            new_sensor["installation_date"] = event.event_date.isoformat()
            new_sensor["decommission_date"] = "NA"
            new_sensor["instrument_type"] = event.brand
            new_sensor["serial_number"] = "NA"
            new_sensor["source_file"] = "Station and Instrument Status.xlsx"
            new_sensor["parsing_confidence"] = (
                f"added from Station and Instrument Status.xlsx ({event.station_name} visit "
                f"{event.event_date}, {event.visit_type}) via compare_status_with_toml.py on "
                f"{today_note}; please verify"
            )

            last_sensor = group_sensors[-1] if group_sensors else None
            if last_sensor is not None and str(last_sensor.get("decommission_date", "")).strip().upper() in NA_TOKENS:
                if prompt_yes_no(
                    f"    Also set decommission_date of '{last_sensor.get('name')}' to {event.event_date}?"
                ):
                    set_with_note(
                        last_sensor,
                        "decommission_date",
                        event.event_date.isoformat(),
                        f"closed out per new {new_name} added {today_note}",
                    )

            insert_sensor(doc, last_sensor, new_sensor)
            group_sensors = list(group_sensors) + [new_sensor]
            dirty = True

    return dirty


def process_station(
    toml_path: Path,
    all_events: list,
    xlsx_names: list,
    mapping_rows: list,
    mapping_path: Path,
    used_event_ids: set,
    tolerance_days: int,
    interactive: bool,
    verbose: bool,
) -> None:
    text = toml_path.read_text(encoding="utf-8")
    doc = tomlkit.parse(text)
    sensors = doc.get("sensor", [])

    print(f"\n=== {toml_path.name} ===")

    file_uses_station_id = any(s.get("station_id") for s in sensors)

    groups = {}
    group_order = []
    for sensor in sensors:
        code = effective_station_code(toml_path.stem, sensor)
        if code not in groups:
            groups[code] = []
            group_order.append(code)
        groups[code].append(sensor)

    dirty = False
    for code in group_order:
        names = resolve_names_for_station(code, xlsx_names, mapping_rows, mapping_path, interactive)
        group_events = [e for e in all_events if e.station_name in names]
        if process_group(
            doc,
            code,
            groups[code],
            group_events,
            used_event_ids,
            tolerance_days,
            interactive,
            verbose,
            file_uses_station_id,
        ):
            dirty = True

    if dirty:
        toml_path.write_text(tomlkit.dumps(doc), encoding="utf-8")
        print(f"  -> wrote changes to {toml_path}")


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #

def parse_args():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--xlsx", type=Path, default=DEFAULT_XLSX, help="Path to the status workbook")
    p.add_argument("--stations-dir", type=Path, default=DEFAULT_STATIONS_DIR, help="Folder of station TOML files")
    p.add_argument("--mapping-file", type=Path, default=DEFAULT_MAPPING_FILE, help="Station<->Excel Station Name mapping cache")
    p.add_argument("--station", help="Only process one station (TOML filename stem, e.g. CEN)")
    p.add_argument("--tolerance-days", type=int, default=60, help="Date tolerance for matching a visit to a TOML sensor record")
    p.add_argument("--report-only", action="store_true", help="Never prompt or write; just print the comparison")
    p.add_argument("--verbose", action="store_true", help="Also print sensors that match cleanly")
    return p.parse_args()


def main():
    args = parse_args()

    if not args.xlsx.exists():
        sys.exit(f"Excel file not found: {args.xlsx}")
    if not args.stations_dir.exists():
        sys.exit(f"Stations folder not found: {args.stations_dir}")

    visits = load_visits(args.xlsx)
    events, suppressed_notes = build_events(visits)
    xlsx_names = sorted({v.station_name for v in visits})
    mapping_rows = load_mapping(args.mapping_file)

    if suppressed_notes and args.verbose:
        print("Vaisala-over-Lufft suppressions:")
        for note in suppressed_notes:
            print(f"  {note}")

    toml_files = sorted(args.stations_dir.glob("*.toml"))
    if args.station:
        toml_files = [f for f in toml_files if f.stem.upper() == args.station.upper()]
        if not toml_files:
            sys.exit(f"No TOML file found for station '{args.station}' in {args.stations_dir}")

    interactive = not args.report_only
    used_event_ids: set = set()

    for toml_path in toml_files:
        process_station(
            toml_path,
            events,
            xlsx_names,
            mapping_rows,
            args.mapping_file,
            used_event_ids,
            args.tolerance_days,
            interactive,
            args.verbose,
        )

    print("\nDone.")


if __name__ == "__main__":
    main()
