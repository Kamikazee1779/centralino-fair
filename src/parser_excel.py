"""Parser for the weekly Centralino Excel workbook.

This module reads the original .xlsx workbook directly and converts it into
clean, normalized Python structures that the fairness engine can consume.

Design goals
------------
1. Preserve the original Excel as the source of truth.
2. Make parsing deterministic and easy to debug.
3. Keep the parser independent from the assignment/fairness logic.
4. Export optional normalized CSV files for inspection and versioned debugging.

Assumptions based on the current workbook layout
------------------------------------------------
- Row 1 contains the day labels (e.g. "Lunedì", "Martedì", ...).
- Row 2 contains slot end times for each day block.
- Row 3 contains slot start times for each day block.
- Column A contains the meaningful row labels / person names.
- Rows with labels like "MATRICOLE" or "SECONDI ANNO" are section separators.
- The special row "FRANCELIZ" represents the centralinista delegated coverage.
- Availability cells are booleans (True / False) or empty.

Why row 2 = end and row 3 = start?
----------------------------------
That is what the uploaded workbook encodes. For example, in the first day block:
- row 3, col C = 09:30
- row 2, col C = 10:20
So the slot represented by column C is 09:30 -> 10:20.
"""

from __future__ import annotations

from dataclasses import dataclass, asdict
from datetime import datetime, time
from pathlib import Path
from typing import Dict, Iterable, List, Optional
import argparse
import csv
import json

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet


# -----------------------------
# Data structures
# -----------------------------

@dataclass(frozen=True)
class Slot:
    """One discrete time slot in the week.

    Attributes:
        slot_id: Stable identifier built from day + start + end.
        day: Human-readable day label from the workbook.
        column_index: Original Excel column index where the slot was found.
        start_time: Slot start time.
        end_time: Slot end time.
        duration_minutes: Slot duration in minutes.
        day_order: Monotonic order of the day block in the workbook.
        slot_order_within_day: Position of the slot inside its day block.
    """

    slot_id: str
    day: str
    column_index: int
    start_time: str
    end_time: str
    duration_minutes: int
    day_order: int
    slot_order_within_day: int


@dataclass(frozen=True)
class Person:
    """One person parsed from the workbook."""

    name: str
    category: str  # 'primo_anno' or 'secondo_anno'
    row_index: int
    is_franceliz: bool = False


@dataclass
class ParseResult:
    """Complete normalized result returned by the parser.

    Attributes:
        workbook_path: Original input path.
        sheet_name: Sheet actually parsed.
        slots: Ordered list of parsed slots.
        people: Ordered list of parsed people excluding FRANCELIZ.
        franceliz: The special FRANCELIZ row as a Person.
        availability: Mapping person_name -> slot_id -> available bool.
        franceliz_coverage: Mapping slot_id -> covered_by_franceliz bool.
    """

    workbook_path: str
    sheet_name: str
    slots: List[Slot]
    people: List[Person]
    franceliz: Person
    availability: Dict[str, Dict[str, bool]]
    franceliz_coverage: Dict[str, bool]


# -----------------------------
# Parsing helpers
# -----------------------------

SECTION_LABELS_TO_SKIP = {
    "MATRICOLE",
    "SECONDI ANNO",
}

FRANCELIZ_LABEL = "FRANCELIZ"


def _normalize_string(value: object) -> str:
    """Return a stripped string representation.

    We centralize this because spreadsheet cells may contain stray spaces.
    Using a single normalization rule reduces subtle parsing bugs.
    """
    if value is None:
        return ""
    return str(value).strip()



def _normalize_bool(value: object) -> bool:
    """Convert the workbook cell value into a boolean availability.

    Current workbook cells are booleans, but we support a few textual fallbacks
    to make the parser slightly more robust to future edits.
    """
    if isinstance(value, bool):
        return value
    if value is None:
        return False
    if isinstance(value, (int, float)):
        return bool(value)

    text = _normalize_string(value).lower()
    return text in {"true", "vero", "1", "x", "yes", "si", "sì"}



def _excel_time_to_string(value: object) -> str:
    """Normalize an Excel time-like value to HH:MM.

    The uploaded workbook stores times as `datetime.time`, but this helper makes
    the parser resilient if a future workbook uses datetimes or time-like strings.
    """
    if isinstance(value, time):
        return value.strftime("%H:%M")
    if isinstance(value, datetime):
        return value.strftime("%H:%M")

    text = _normalize_string(value)
    if not text:
        raise ValueError("Found an empty time cell while parsing slot headers.")

    # Accept already normalized strings like '09:30' or '9:30'.
    for fmt in ("%H:%M", "%H.%M"):
        try:
            parsed = datetime.strptime(text, fmt)
            return parsed.strftime("%H:%M")
        except ValueError:
            pass

    raise ValueError(f"Unsupported time value in workbook: {value!r}")



def _minutes_between(start_hhmm: str, end_hhmm: str) -> int:
    """Return slot duration in minutes.

    We intentionally compute duration from the header every time instead of
    hardcoding 60-minute slots because the workbook contains irregular slots
    such as 09:30-10:20 (50 min) and 13:20-14:00 (40 min).
    """
    start = datetime.strptime(start_hhmm, "%H:%M")
    end = datetime.strptime(end_hhmm, "%H:%M")
    delta = end - start
    minutes = int(delta.total_seconds() // 60)
    if minutes <= 0:
        raise ValueError(
            f"Non-positive slot duration detected: {start_hhmm} -> {end_hhmm}"
        )
    return minutes



def _build_slot_id(day: str, start_hhmm: str, end_hhmm: str) -> str:
    """Build a stable slot identifier.

    This ID is human-readable and safe to use as a key in CSV/JSON outputs.
    """
    day_slug = (
        day.lower()
        .replace("ì", "i")
        .replace("à", "a")
        .replace("è", "e")
        .replace("é", "e")
        .replace(" ", "_")
    )
    return f"{day_slug}_{start_hhmm.replace(':', '')}_{end_hhmm.replace(':', '')}"



def detect_day_blocks(ws: Worksheet) -> List[dict]:
    """Detect weekly day blocks from row 1.

    We scan row 1 because the current workbook stores day labels exactly there.
    Every non-empty cell in row 1 is treated as the start of a day block.

    Returns a list of dictionaries with:
        - day_name
        - start_col
        - end_col
        - day_order
    """
    day_cells = []
    for col in range(1, ws.max_column + 1):
        value = _normalize_string(ws.cell(row=1, column=col).value)
        if value:
            day_cells.append((col, value))

    if not day_cells:
        raise ValueError("No day labels found in row 1. Workbook layout not recognized.")

    blocks: List[dict] = []
    for idx, (start_col, day_name) in enumerate(day_cells):
        if idx < len(day_cells) - 1:
            next_start_col = day_cells[idx + 1][0]
            end_col = next_start_col - 2  # keep one separator column between day blocks
        else:
            # Infer the block width from row 2/3 by scanning until times stop.
            end_col = start_col
            while end_col + 1 <= ws.max_column:
                next_start = ws.cell(row=3, column=end_col + 1).value
                next_end = ws.cell(row=2, column=end_col + 1).value
                if next_start is None and next_end is None:
                    break
                end_col += 1

        blocks.append(
            {
                "day_name": day_name,
                "start_col": start_col,
                "end_col": end_col,
                "day_order": idx,
            }
        )

    return blocks



def parse_slots(ws: Worksheet) -> List[Slot]:
    """Parse all slots from the workbook in chronological workbook order."""
    blocks = detect_day_blocks(ws)
    slots: List[Slot] = []

    for block in blocks:
        day_name = block["day_name"]
        start_col = block["start_col"]
        end_col = block["end_col"]
        day_order = block["day_order"]

        slot_order_within_day = 0
        for col in range(start_col, end_col + 1):
            raw_start = ws.cell(row=3, column=col).value
            raw_end = ws.cell(row=2, column=col).value

            # Skip columns inside the block that do not carry a real slot.
            if raw_start is None and raw_end is None:
                continue
            if raw_start is None or raw_end is None:
                raise ValueError(
                    f"Incomplete slot header in day '{day_name}' at column {col}."
                )

            start_hhmm = _excel_time_to_string(raw_start)
            end_hhmm = _excel_time_to_string(raw_end)
            duration_minutes = _minutes_between(start_hhmm, end_hhmm)
            slot_id = _build_slot_id(day_name, start_hhmm, end_hhmm)

            slots.append(
                Slot(
                    slot_id=slot_id,
                    day=day_name,
                    column_index=col,
                    start_time=start_hhmm,
                    end_time=end_hhmm,
                    duration_minutes=duration_minutes,
                    day_order=day_order,
                    slot_order_within_day=slot_order_within_day,
                )
            )
            slot_order_within_day += 1

    if not slots:
        raise ValueError("No slots were parsed from the workbook.")

    return slots



def parse_people(ws: Worksheet) -> tuple[List[Person], Person]:
    """Parse the people section from column A.

    Why use column A only?
    ----------------------
    The workbook duplicates labels on the far-right side. Column A is the primary
    semantic anchor and is enough to reconstruct people and section boundaries.

    Category rule
    -------------
    - Before the row 'SECONDI ANNO' -> 'primo_anno'
    - After that row -> 'secondo_anno'
    """
    people: List[Person] = []
    franceliz: Optional[Person] = None
    current_category = "primo_anno"

    for row in range(1, ws.max_row + 1):
        label = _normalize_string(ws.cell(row=row, column=1).value)
        if not label:
            continue

        upper_label = label.upper()

        if upper_label in SECTION_LABELS_TO_SKIP:
            if upper_label == "SECONDI ANNO":
                current_category = "secondo_anno"
            continue

        # Ignore top-level non-person rows before the real list starts.
        if row < 5:
            continue

        if upper_label == FRANCELIZ_LABEL:
            franceliz = Person(
                name=label,
                category="staff",
                row_index=row,
                is_franceliz=True,
            )
            continue

        people.append(Person(name=label, category=current_category, row_index=row))

    if franceliz is None:
        raise ValueError("FRANCELIZ row was not found in column A.")
    if not people:
        raise ValueError("No people rows were parsed from column A.")

    return people, franceliz



def parse_availability_matrix(
    ws: Worksheet,
    people: Iterable[Person],
    slots: Iterable[Slot],
) -> Dict[str, Dict[str, bool]]:
    """Parse person availability as person_name -> slot_id -> bool."""
    availability: Dict[str, Dict[str, bool]] = {}

    for person in people:
        person_map: Dict[str, bool] = {}
        for slot in slots:
            raw_value = ws.cell(row=person.row_index, column=slot.column_index).value
            person_map[slot.slot_id] = _normalize_bool(raw_value)
        availability[person.name] = person_map

    return availability



def parse_franceliz_coverage(
    ws: Worksheet,
    franceliz: Person,
    slots: Iterable[Slot],
) -> Dict[str, bool]:
    """Parse FRANCELIZ slot coverage as slot_id -> bool."""
    coverage: Dict[str, bool] = {}
    for slot in slots:
        raw_value = ws.cell(row=franceliz.row_index, column=slot.column_index).value
        coverage[slot.slot_id] = _normalize_bool(raw_value)
    return coverage


# -----------------------------
# Public API
# -----------------------------


def parse_weekly_workbook(workbook_path: str | Path, sheet_name: Optional[str] = None) -> ParseResult:
    """Parse the weekly Centralino workbook and return a normalized result."""
    workbook_path = Path(workbook_path)
    if not workbook_path.exists():
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    wb = load_workbook(workbook_path, data_only=True)
    if sheet_name is None:
        ws = wb[wb.sheetnames[0]]
    else:
        ws = wb[sheet_name]

    slots = parse_slots(ws)
    people, franceliz = parse_people(ws)
    availability = parse_availability_matrix(ws, people, slots)
    franceliz_coverage = parse_franceliz_coverage(ws, franceliz, slots)

    return ParseResult(
        workbook_path=str(workbook_path),
        sheet_name=ws.title,
        slots=slots,
        people=people,
        franceliz=franceliz,
        availability=availability,
        franceliz_coverage=franceliz_coverage,
    )


# -----------------------------
# Optional exports for debugging / downstream steps
# -----------------------------


def export_slots_csv(result: ParseResult, output_path: str | Path) -> None:
    """Export normalized slots to CSV."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "slot_id",
                "day",
                "column_index",
                "start_time",
                "end_time",
                "duration_minutes",
                "day_order",
                "slot_order_within_day",
            ],
        )
        writer.writeheader()
        for slot in result.slots:
            writer.writerow(asdict(slot))



def export_people_csv(result: ParseResult, output_path: str | Path) -> None:
    """Export normalized people to CSV."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=["name", "category", "row_index", "is_franceliz"],
        )
        writer.writeheader()
        for person in result.people:
            writer.writerow(asdict(person))
        writer.writerow(asdict(result.franceliz))



def export_availability_csv(result: ParseResult, output_path: str | Path) -> None:
    """Export the normalized person availability matrix to long CSV.

    Long format is chosen because it is easier to debug, filter, and compare than
    a huge wide matrix. Each row becomes one (person, slot) fact.
    """
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "person_name",
                "category",
                "slot_id",
                "day",
                "start_time",
                "end_time",
                "duration_minutes",
                "available",
            ],
        )
        writer.writeheader()

        people_by_name = {person.name: person for person in result.people}
        slots_by_id = {slot.slot_id: slot for slot in result.slots}

        for person_name, slot_map in result.availability.items():
            person = people_by_name[person_name]
            for slot_id, available in slot_map.items():
                slot = slots_by_id[slot_id]
                writer.writerow(
                    {
                        "person_name": person_name,
                        "category": person.category,
                        "slot_id": slot_id,
                        "day": slot.day,
                        "start_time": slot.start_time,
                        "end_time": slot.end_time,
                        "duration_minutes": slot.duration_minutes,
                        "available": available,
                    }
                )



def export_franceliz_csv(result: ParseResult, output_path: str | Path) -> None:
    """Export FRANCELIZ coverage in long CSV format."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    slots_by_id = {slot.slot_id: slot for slot in result.slots}

    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "slot_id",
                "day",
                "start_time",
                "end_time",
                "duration_minutes",
                "franceliz_covers_slot",
            ],
        )
        writer.writeheader()
        for slot_id, covered in result.franceliz_coverage.items():
            slot = slots_by_id[slot_id]
            writer.writerow(
                {
                    "slot_id": slot_id,
                    "day": slot.day,
                    "start_time": slot.start_time,
                    "end_time": slot.end_time,
                    "duration_minutes": slot.duration_minutes,
                    "franceliz_covers_slot": covered,
                }
            )



def export_summary_json(result: ParseResult, output_path: str | Path) -> None:
    """Export a compact JSON summary useful for fast sanity checks."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    summary = {
        "workbook_path": result.workbook_path,
        "sheet_name": result.sheet_name,
        "people_count": len(result.people),
        "slot_count": len(result.slots),
        "days": sorted({slot.day for slot in result.slots}),
        "franceliz_name": result.franceliz.name,
    }
    output_path.write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")



def export_all_normalized(result: ParseResult, output_dir: str | Path) -> None:
    """Export all normalized artifacts derived from the parse result."""
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    export_slots_csv(result, output_dir / "slots_normalized.csv")
    export_people_csv(result, output_dir / "people_normalized.csv")
    export_availability_csv(result, output_dir / "availability_normalized.csv")
    export_franceliz_csv(result, output_dir / "franceliz_normalized.csv")
    export_summary_json(result, output_dir / "parse_summary.json")


# -----------------------------
# CLI entry point
# -----------------------------


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Parse the weekly Centralino Excel workbook into normalized artifacts."
    )
    parser.add_argument("workbook_path", help="Path to the input .xlsx workbook")
    parser.add_argument(
        "--sheet-name",
        default=None,
        help="Optional sheet name. Defaults to the first sheet.",
    )
    parser.add_argument(
        "--output-dir",
        default="normalized_output",
        help="Directory where normalized CSV/JSON artifacts will be written.",
    )
    return parser



def main() -> None:
    parser = build_arg_parser()
    args = parser.parse_args()

    result = parse_weekly_workbook(args.workbook_path, sheet_name=args.sheet_name)
    export_all_normalized(result, args.output_dir)

    print(
        f"Parsed workbook '{result.workbook_path}' successfully: "
        f"{len(result.people)} people, {len(result.slots)} slots, "
        f"sheet='{result.sheet_name}'."
    )
    print(f"Normalized artifacts written to: {Path(args.output_dir).resolve()}")


if __name__ == "__main__":
    main()
