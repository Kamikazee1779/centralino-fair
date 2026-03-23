
from __future__ import annotations

"""Confirmation/update script for weekly Centralino assignments (V3).

V3 adapts the confirmation phase to the upgraded human-review workflow:
1. The coordinator edits choices directly inside `Vista_Preview`.
2. `Selezione_Umana` is now a hidden technical mirror sheet, fed by formulas.
3. Special events are valid final selections and must *not* accumulate minutes.
4. Historical state must still be updated only after strong validation.
5. V3.1 bugfix: validation now reads parser availability using the correct
   nested-dict shape `parsed.availability[person_name][slot_id]`.

This version stays minimally invasive:
- parser contract unchanged
- fairness contract unchanged
- downstream launcher flow unchanged
"""

from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional
import argparse
import csv
import shutil

from openpyxl import load_workbook

from parser_excel import ParseResult, parse_weekly_workbook
from fairness_engine import PersonState, load_fairness_config, load_people_state


SELECTION_SHEET_DEFAULT = "Selezione_Umana"
SCOPERTO_LABEL = "SCOPERTO"
SPECIAL_EVENT_LABELS = {
    "Tertulia con Ospite",
    "JUMP",
    "Festeggiamento",
    "Evento Speciale",
}

REVIEW_REQUIRED_COLUMNS = {
    "slot_global_id",
    "slot_id",
    "giorno",
    "ora_inizio",
    "ora_fine",
    "durata_min",
    "opzione_1",
    "score_1",
    "opzione_2",
    "score_2",
    "opzione_3",
    "score_3",
    "opzione_4",
    "scelta_finale",
    "note",
}

REVIEW_OPTIONAL_COLUMNS = {
    "evento_speciale_1",
    "evento_speciale_2",
    "evento_speciale_3",
    "evento_speciale_4",
    "preview_cell_ref",
}


@dataclass(frozen=True)
class ReviewSelectionRow:
    """One row extracted from the hidden Selezione_Umana worksheet."""

    slot_global_id: int
    slot_id: str
    giorno: str
    ora_inizio: str
    ora_fine: str
    durata_min: int
    opzione_1: str
    opzione_2: str
    opzione_3: str
    opzione_4: str
    scelta_finale: str
    note: str
    evento_speciale_1: str = ""
    evento_speciale_2: str = ""
    evento_speciale_3: str = ""
    evento_speciale_4: str = ""
    preview_cell_ref: str = ""


@dataclass(frozen=True)
class AppliedAssignment:
    """One confirmed assignment actually applied to the historical state."""

    slot_id: str
    giorno: str
    ora_inizio: str
    ora_fine: str
    durata_min: int
    raccomandato: str
    assegnato_finale: str
    tipo_conferma: str
    note: str


# ---------------------------------------------------------------------------
# Workbook reading helpers
# ---------------------------------------------------------------------------


def _normalize_text(value: object) -> str:
    return "" if value is None else str(value).strip()


def load_review_selection_rows(
    review_workbook_path: str | Path,
    selection_sheet_name: str = SELECTION_SHEET_DEFAULT,
) -> List[ReviewSelectionRow]:
    """Read human selections from the review workbook.

    Important:
    - We intentionally read the hidden technical mirror sheet, not Vista_Preview.
    - Workbook is opened with data_only=True so formula-fed mirror values are read
      as resolved values after the coordinator saves the file in Excel.
    """
    review_workbook_path = Path(review_workbook_path)
    if not review_workbook_path.exists():
        raise FileNotFoundError(f"Review workbook not found: {review_workbook_path}")

    wb = load_workbook(review_workbook_path, data_only=True)
    if selection_sheet_name not in wb.sheetnames:
        raise ValueError(
            f"Sheet '{selection_sheet_name}' not found in review workbook. "
            f"Available sheets: {wb.sheetnames}"
        )

    ws = wb[selection_sheet_name]
    header_values = [
        _normalize_text(cell.value) for cell in next(ws.iter_rows(min_row=1, max_row=1))
    ]
    header_map = {name: idx for idx, name in enumerate(header_values)}

    missing = REVIEW_REQUIRED_COLUMNS - set(header_map)
    if missing:
        raise ValueError(
            "Review workbook selection sheet is missing required columns: "
            + ", ".join(sorted(missing))
        )

    rows: List[ReviewSelectionRow] = []
    for excel_row_idx, cells in enumerate(ws.iter_rows(min_row=2), start=2):
        values = [_normalize_text(cell.value) for cell in cells]
        if not any(values):
            continue

        slot_id = values[header_map["slot_id"]]
        giorno = values[header_map["giorno"]]
        ora_inizio = values[header_map["ora_inizio"]]
        ora_fine = values[header_map["ora_fine"]]
        if not slot_id and not giorno and not ora_inizio and not ora_fine:
            continue

        try:
            slot_global_id = int(values[header_map["slot_global_id"]])
        except ValueError as exc:
            raise ValueError(
                f"Selection sheet row {excel_row_idx}: invalid slot_global_id "
                f"'{values[header_map['slot_global_id']]}'"
            ) from exc

        try:
            durata_min = int(values[header_map["durata_min"]])
        except ValueError as exc:
            raise ValueError(
                f"Selection sheet row {excel_row_idx}: invalid durata_min "
                f"'{values[header_map['durata_min']]}'"
            ) from exc

        def _opt(name: str) -> str:
            idx = header_map.get(name)
            return values[idx] if idx is not None and idx < len(values) else ""

        rows.append(
            ReviewSelectionRow(
                slot_global_id=slot_global_id,
                slot_id=slot_id,
                giorno=giorno,
                ora_inizio=ora_inizio,
                ora_fine=ora_fine,
                durata_min=durata_min,
                opzione_1=values[header_map["opzione_1"]],
                opzione_2=values[header_map["opzione_2"]],
                opzione_3=values[header_map["opzione_3"]],
                opzione_4=values[header_map["opzione_4"]],
                scelta_finale=values[header_map["scelta_finale"]],
                note=values[header_map["note"]],
                evento_speciale_1=_opt("evento_speciale_1"),
                evento_speciale_2=_opt("evento_speciale_2"),
                evento_speciale_3=_opt("evento_speciale_3"),
                evento_speciale_4=_opt("evento_speciale_4"),
                preview_cell_ref=_opt("preview_cell_ref"),
            )
        )

    if not rows:
        raise ValueError(
            f"No data rows found in review workbook sheet '{selection_sheet_name}'."
        )

    rows.sort(key=lambda row: row.slot_global_id)
    return rows


# ---------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------


def validate_review_selection_against_workbook(
    rows: Iterable[ReviewSelectionRow],
    parsed: ParseResult,
    state: Dict[str, PersonState],
) -> None:
    """Validate the reviewed workbook before touching historical state.

    Validation rules
    ----------------
    1. Every slot requiring human coverage must appear exactly once.
    2. Each final selection must be one of the slot-specific allowed choices.
    3. Person selections must:
       - exist in state,
       - exist as regular person in the parsed workbook,
       - be active,
       - be available in that exact slot.
    4. SCOPERTO is valid.
    5. Special events are valid but must never accrue minutes.
    """
    parsed_slot_ids = {slot.slot_id for slot in parsed.slots}
    slots_requiring_coverage = {
        slot.slot_id
        for slot in parsed.slots
        if not parsed.franceliz_coverage.get(slot.slot_id, False)
    }
    parsed_people_names = {person.name for person in parsed.people}

    errors: List[str] = []
    seen_slot_ids: set[str] = set()

    rows = list(rows)
    review_slot_ids = {row.slot_id for row in rows}

    missing_in_review = sorted(slots_requiring_coverage - review_slot_ids)
    extra_in_review = sorted(review_slot_ids - slots_requiring_coverage)
    if missing_in_review:
        errors.append(
            "Review workbook is missing slots that require coverage: "
            + ", ".join(missing_in_review)
        )
    if extra_in_review:
        errors.append(
            "Review workbook contains slots that should not be human-reviewed: "
            + ", ".join(extra_in_review)
        )

    for idx, row in enumerate(rows, start=2):
        slot_id = row.slot_id

        if slot_id in seen_slot_ids:
            errors.append(f"Row {idx}: duplicate slot_id '{slot_id}' in review workbook.")
            continue
        seen_slot_ids.add(slot_id)

        if slot_id not in parsed_slot_ids:
            errors.append(
                f"Row {idx}: unknown slot_id '{slot_id}' not found in weekly workbook."
            )
            continue

        if parsed.franceliz_coverage.get(slot_id, False):
            errors.append(
                f"Row {idx}, slot '{slot_id}': slot is covered by FRANCELIZ and "
                "should not appear in Selezione_Umana."
            )
            continue

        valid_options = [
            opt for opt in [row.opzione_1, row.opzione_2, row.opzione_3, row.opzione_4] if opt
        ]
        valid_options.extend(
            [
                opt
                for opt in [
                    row.evento_speciale_1,
                    row.evento_speciale_2,
                    row.evento_speciale_3,
                    row.evento_speciale_4,
                ]
                if opt
            ]
        )

        if row.opzione_4 != SCOPERTO_LABEL:
            errors.append(
                f"Row {idx}, slot '{slot_id}': opzione_4 must be '{SCOPERTO_LABEL}', "
                f"got '{row.opzione_4}'."
            )

        if not row.scelta_finale:
            errors.append(
                f"Row {idx}, slot '{slot_id}': scelta_finale is blank. Use one of the "
                "dropdown options explicitly."
            )
            continue

        if row.scelta_finale not in valid_options:
            errors.append(
                f"Row {idx}, slot '{slot_id}': scelta_finale '{row.scelta_finale}' "
                f"is not among allowed options {valid_options}."
            )
            continue

        if row.scelta_finale == SCOPERTO_LABEL:
            continue

        if row.scelta_finale in SPECIAL_EVENT_LABELS:
            continue

        if row.scelta_finale not in state:
            errors.append(
                f"Row {idx}, slot '{slot_id}': final assignee '{row.scelta_finale}' "
                "does not exist in stato_persone.csv."
            )
            continue

        if row.scelta_finale not in parsed_people_names:
            errors.append(
                f"Row {idx}, slot '{slot_id}': final assignee '{row.scelta_finale}' "
                "is not present as a regular person in the workbook."
            )
            continue

        if not state[row.scelta_finale].active:
            errors.append(
                f"Row {idx}, slot '{slot_id}': final assignee '{row.scelta_finale}' "
                "is marked inactive in stato_persone.csv."
            )
            continue

        person_availability = parsed.availability.get(row.scelta_finale, {})
        is_available = bool(person_availability.get(slot_id, False))
        if not is_available:
            errors.append(
                f"Row {idx}, slot '{slot_id}': final assignee '{row.scelta_finale}' "
                "is not available in the weekly workbook."
            )

    if errors:
        raise ValueError("\n".join(errors))


# ---------------------------------------------------------------------------
# State update
# ---------------------------------------------------------------------------


def apply_confirmed_assignments(
    rows: Iterable[ReviewSelectionRow], state: Dict[str, PersonState]
) -> List[AppliedAssignment]:
    """Apply human-confirmed final selections to in-memory historical state."""
    applied: List[AppliedAssignment] = []

    for row in rows:
        recommended = row.opzione_1
        assigned_final = row.scelta_finale

        if assigned_final == SCOPERTO_LABEL:
            applied.append(
                AppliedAssignment(
                    slot_id=row.slot_id,
                    giorno=row.giorno,
                    ora_inizio=row.ora_inizio,
                    ora_fine=row.ora_fine,
                    durata_min=row.durata_min,
                    raccomandato=recommended,
                    assegnato_finale=SCOPERTO_LABEL,
                    tipo_conferma="lasciato_scoperto",
                    note=row.note,
                )
            )
            continue

        if assigned_final in SPECIAL_EVENT_LABELS:
            applied.append(
                AppliedAssignment(
                    slot_id=row.slot_id,
                    giorno=row.giorno,
                    ora_inizio=row.ora_inizio,
                    ora_fine=row.ora_fine,
                    durata_min=row.durata_min,
                    raccomandato=recommended,
                    assegnato_finale=assigned_final,
                    tipo_conferma="evento_speciale",
                    note=row.note,
                )
            )
            continue

        state[assigned_final].historical_minutes += row.durata_min

        tipo_conferma = (
            "confermato_raccomandato"
            if assigned_final == recommended
            else "modifica_manual"
        )

        applied.append(
            AppliedAssignment(
                slot_id=row.slot_id,
                giorno=row.giorno,
                ora_inizio=row.ora_inizio,
                ora_fine=row.ora_fine,
                durata_min=row.durata_min,
                raccomandato=recommended,
                assegnato_finale=assigned_final,
                tipo_conferma=tipo_conferma,
                note=row.note,
            )
        )

    return applied


# ---------------------------------------------------------------------------
# Output helpers
# ---------------------------------------------------------------------------


def backup_file(source_path: str | Path, backup_dir: str | Path) -> Path:
    source_path = Path(source_path)
    backup_dir = Path(backup_dir)
    backup_dir.mkdir(parents=True, exist_ok=True)

    destination = backup_dir / f"{source_path.stem}.pre_conferma{source_path.suffix}"
    shutil.copy2(source_path, destination)
    return destination


def write_updated_state_csv(state: Dict[str, PersonState], output_path: str | Path) -> None:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with output_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=["nome", "categoria", "peso_equita", "minuti_accumulati", "attivo", "note"],
        )
        writer.writeheader()
        for name in sorted(state):
            person = state[name]
            writer.writerow(
                {
                    "nome": person.name,
                    "categoria": person.category,
                    "peso_equita": person.fairness_weight,
                    "minuti_accumulati": person.historical_minutes,
                    "attivo": int(person.active),
                    "note": "",
                }
            )


def write_applied_assignments_csv(
    applied: Iterable[AppliedAssignment], output_path: str | Path
) -> None:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with output_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "slot_id",
                "giorno",
                "ora_inizio",
                "ora_fine",
                "durata_min",
                "raccomandato",
                "assegnato_finale",
                "tipo_conferma",
                "note",
            ],
        )
        writer.writeheader()
        for row in applied:
            writer.writerow(row.__dict__)


def write_update_summary_csv(
    applied: Iterable[AppliedAssignment],
    updated_state: Dict[str, PersonState],
    original_state: Dict[str, PersonState],
    output_path: str | Path,
) -> None:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    delta_by_person: Dict[str, int] = {name: 0 for name in updated_state}
    for row in applied:
        if row.assegnato_finale in delta_by_person:
            delta_by_person[row.assegnato_finale] += row.durata_min

    with output_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "nome",
                "categoria",
                "peso_equita",
                "minuti_pre_conferma",
                "minuti_aggiunti_settimana",
                "minuti_post_conferma",
                "attivo",
            ],
        )
        writer.writeheader()
        for name in sorted(updated_state):
            before = original_state[name]
            after = updated_state[name]
            writer.writerow(
                {
                    "nome": name,
                    "categoria": after.category,
                    "peso_equita": after.fairness_weight,
                    "minuti_pre_conferma": before.historical_minutes,
                    "minuti_aggiunti_settimana": delta_by_person[name],
                    "minuti_post_conferma": after.historical_minutes,
                    "attivo": int(after.active),
                }
            )


def write_review_selections_snapshot_csv(
    rows: Iterable[ReviewSelectionRow], output_path: str | Path
) -> None:
    """Persist exactly what the human selected for audit/debugging."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with output_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "slot_global_id",
                "slot_id",
                "giorno",
                "ora_inizio",
                "ora_fine",
                "durata_min",
                "opzione_1",
                "opzione_2",
                "opzione_3",
                "opzione_4",
                "scelta_finale",
                "note",
                "evento_speciale_1",
                "evento_speciale_2",
                "evento_speciale_3",
                "evento_speciale_4",
                "preview_cell_ref",
            ],
        )
        writer.writeheader()
        for row in rows:
            writer.writerow(row.__dict__)


def clone_state(state: Dict[str, PersonState]) -> Dict[str, PersonState]:
    return {
        name: PersonState(
            name=person.name,
            category=person.category,
            fairness_weight=person.fairness_weight,
            historical_minutes=person.historical_minutes,
            active=person.active,
            simulated_week_minutes=person.simulated_week_minutes,
        )
        for name, person in state.items()
    }


# ---------------------------------------------------------------------------
# Public pipeline
# ---------------------------------------------------------------------------


def run_conferma(
    workbook_path: str | Path,
    review_workbook_path: str | Path,
    state_csv_path: str | Path,
    config_path: str | Path,
    output_dir: str | Path,
    updated_state_filename: str = "stato_persone_post_conferma.csv",
    backup_original_state: bool = True,
    sheet_name: Optional[str] = None,
    selection_sheet_name: str = SELECTION_SHEET_DEFAULT,
) -> None:
    parsed = parse_weekly_workbook(workbook_path, sheet_name=sheet_name)
    config = load_fairness_config(config_path)
    original_state = load_people_state(state_csv_path, config)
    updated_state = clone_state(original_state)
    review_rows = load_review_selection_rows(
        review_workbook_path, selection_sheet_name=selection_sheet_name
    )

    validate_review_selection_against_workbook(review_rows, parsed, updated_state)
    applied = apply_confirmed_assignments(review_rows, updated_state)

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    if backup_original_state:
        backup_file(state_csv_path, output_dir / "backup")

    write_review_selections_snapshot_csv(review_rows, output_dir / "review_selections_snapshot.csv")
    write_updated_state_csv(updated_state, output_dir / updated_state_filename)
    write_applied_assignments_csv(applied, output_dir / "applied_assignments.csv")
    write_update_summary_csv(
        applied, updated_state, original_state, output_dir / "people_summary_post_conferma.csv"
    )

    assigned = sum(
        1 for row in applied if row.assegnato_finale not in {SCOPERTO_LABEL, *SPECIAL_EVENT_LABELS}
    )
    uncovered = sum(1 for row in applied if row.assegnato_finale == SCOPERTO_LABEL)
    special_events = sum(1 for row in applied if row.assegnato_finale in SPECIAL_EVENT_LABELS)

    print(
        "Conferma V3 completed successfully: "
        f"{assigned} confirmed person-assignments, "
        f"{special_events} special-event slots, "
        f"{uncovered} uncovered slots."
    )
    print(f"Outputs written to: {output_dir.resolve()}")


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Validate final weekly assignments from review_settimana.xlsx and update Centralino historical state."
    )
    parser.add_argument("workbook_path", help="Path to the weekly source .xlsx workbook")
    parser.add_argument(
        "--review-workbook",
        required=True,
        help="Path to review_settimana.xlsx edited by the centralino team",
    )
    parser.add_argument(
        "--state-csv",
        required=True,
        help="Path to current stato_persone.csv",
    )
    parser.add_argument(
        "--config",
        required=True,
        help="Path to config_fairness.json",
    )
    parser.add_argument(
        "--output-dir",
        default="output_conferma",
        help="Directory where updated state and confirmation artifacts will be written.",
    )
    parser.add_argument(
        "--updated-state-filename",
        default="stato_persone_post_conferma.csv",
        help="Filename for the updated historical state CSV inside output-dir.",
    )
    parser.add_argument(
        "--sheet-name",
        default=None,
        help="Optional sheet name for the weekly source workbook. Defaults to the first sheet.",
    )
    parser.add_argument(
        "--selection-sheet-name",
        default=SELECTION_SHEET_DEFAULT,
        help=(
            "Worksheet inside the review workbook containing the mirrored human "
            f"choices. Default: {SELECTION_SHEET_DEFAULT}"
        ),
    )
    parser.add_argument(
        "--no-backup",
        action="store_true",
        help="Disable backup copy of the original state CSV.",
    )
    return parser


def main() -> None:
    parser = build_arg_parser()
    args = parser.parse_args()

    run_conferma(
        workbook_path=args.workbook_path,
        review_workbook_path=args.review_workbook,
        state_csv_path=args.state_csv,
        config_path=args.config,
        output_dir=args.output_dir,
        updated_state_filename=args.updated_state_filename,
        backup_original_state=not args.no_backup,
        sheet_name=args.sheet_name,
        selection_sheet_name=args.selection_sheet_name,
    )


if __name__ == "__main__":
    main()
