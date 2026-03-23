
from __future__ import annotations

"""
Build the human-review Excel workbook for Centralino weekly assignments (V3).

Key V3 changes
--------------
1. Human review now happens DIRECTLY in the overview sheet (`Vista_Preview`).
   The coordinator edits the weekly schedule itself via dropdown cells.
2. `Selezione_Umana` remains as a technical mirror sheet so downstream logic can
   still consume a tabular representation of the human choices with minimal
   disruption. Its `scelta_finale` cells mirror the overview cells by formula.
3. Special events are valid dropdown choices in every human-covered slot:
   - Tertulia con Ospite
   - JUMP
   - Festeggiamento
   - Evento Speciale
4. All special events share the same color family.
5. The parser contract remains unchanged.
"""

from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Tuple
import argparse
import csv

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.properties import CalcProperties


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

REQUIRED_RECOMMENDATION_COLUMNS = {
    "slot_global_id",
    "slot_id",
    "giorno",
    "ora_inizio",
    "ora_fine",
    "durata_min",
    "coperto_da_franceliz",
    "necessita_copertura",
    "stato_slot",
    "scelta_predefinita",
}

REQUIRED_REVIEW_OPTION_COLUMNS = {
    "slot_global_id",
    "slot_id",
    "giorno",
    "ora_inizio",
    "ora_fine",
    "durata_min",
    "stato_slot",
    "candidate_pool_size",
    "opzione_1",
    "opzione_2",
    "opzione_3",
    "opzione_4",
    "score_opzione_1",
    "score_opzione_2",
    "score_opzione_3",
    "score_opzione_4",
    "scelta_predefinita",
    "note",
}

SCOPERTO_LABEL = "SCOPERTO"
FRANCELIZ_LABEL = "FRANCELIZ"
SPECIAL_EVENT_LABELS = [
    "Tertulia con Ospite",
    "JUMP",
    "Festeggiamento",
    "Evento Speciale",
]

DAY_ORDER_FALLBACK = {
    "Lunedì": 0,
    "Lunedi": 0,
    "Martedì": 1,
    "Martedi": 1,
    "Mercoledì": 2,
    "Mercoledi": 2,
    "Giovedì": 3,
    "Giovedi": 3,
    "Venerdì": 4,
    "Venerdi": 4,
    "Sabato": 5,
    "Domenica": 6,
}

SELECTION_HEADERS = [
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
    "evento_speciale_1",
    "evento_speciale_2",
    "evento_speciale_3",
    "evento_speciale_4",
    "preview_cell_ref",
]
SELECTION_COLS = {name: idx + 1 for idx, name in enumerate(SELECTION_HEADERS)}
SCELTA_FINALE_COL_LETTER = get_column_letter(SELECTION_COLS["scelta_finale"])

# ---------------------------------------------------------------------------
# Lightweight row models
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class RecommendationRecord:
    slot_global_id: int
    slot_id: str
    giorno: str
    ora_inizio: str
    ora_fine: str
    durata_min: int
    coperto_da_franceliz: bool
    necessita_copertura: bool
    stato_slot: str
    scelta_predefinita: str


@dataclass(frozen=True)
class ReviewOptionRecord:
    slot_global_id: int
    slot_id: str
    giorno: str
    ora_inizio: str
    ora_fine: str
    durata_min: int
    stato_slot: str
    candidate_pool_size: int
    opzione_1: str
    opzione_2: str
    opzione_3: str
    opzione_4: str
    score_opzione_1: str
    score_opzione_2: str
    score_opzione_3: str
    score_opzione_4: str
    scelta_predefinita: str
    note: str


# ---------------------------------------------------------------------------
# CSV loading helpers
# ---------------------------------------------------------------------------


def _parse_boolish(value: str) -> bool:
    return str(value).strip().lower() in {"1", "true", "vero", "yes", "si", "sì"}


def _load_csv_rows(csv_path: str | Path) -> Tuple[List[dict], List[str]]:
    csv_path = Path(csv_path)
    if not csv_path.exists():
        raise FileNotFoundError(f"CSV not found: {csv_path}")

    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        fieldnames = list(reader.fieldnames or [])
        rows = list(reader)
    return rows, fieldnames


def load_recommendations(csv_path: str | Path) -> List[RecommendationRecord]:
    rows, fieldnames = _load_csv_rows(csv_path)
    missing = REQUIRED_RECOMMENDATION_COLUMNS - set(fieldnames)
    if missing:
        raise ValueError(
            f"Recommendation CSV is missing required columns: {sorted(missing)}"
        )

    out: List[RecommendationRecord] = []
    for row in rows:
        out.append(
            RecommendationRecord(
                slot_global_id=int(row["slot_global_id"]),
                slot_id=row["slot_id"].strip(),
                giorno=row["giorno"].strip(),
                ora_inizio=row["ora_inizio"].strip(),
                ora_fine=row["ora_fine"].strip(),
                durata_min=int(row["durata_min"]),
                coperto_da_franceliz=_parse_boolish(row["coperto_da_franceliz"]),
                necessita_copertura=_parse_boolish(row["necessita_copertura"]),
                stato_slot=row["stato_slot"].strip(),
                scelta_predefinita=row["scelta_predefinita"].strip(),
            )
        )
    out.sort(key=lambda r: r.slot_global_id)
    return out


def load_review_options(csv_path: str | Path) -> List[ReviewOptionRecord]:
    rows, fieldnames = _load_csv_rows(csv_path)
    missing = REQUIRED_REVIEW_OPTION_COLUMNS - set(fieldnames)
    if missing:
        raise ValueError(
            f"Review options CSV is missing required columns: {sorted(missing)}"
        )

    out: List[ReviewOptionRecord] = []
    for row in rows:
        out.append(
            ReviewOptionRecord(
                slot_global_id=int(row["slot_global_id"]),
                slot_id=row["slot_id"].strip(),
                giorno=row["giorno"].strip(),
                ora_inizio=row["ora_inizio"].strip(),
                ora_fine=row["ora_fine"].strip(),
                durata_min=int(row["durata_min"]),
                stato_slot=row["stato_slot"].strip(),
                candidate_pool_size=int(row["candidate_pool_size"]),
                opzione_1=row["opzione_1"].strip(),
                opzione_2=row["opzione_2"].strip(),
                opzione_3=row["opzione_3"].strip(),
                opzione_4=row["opzione_4"].strip(),
                score_opzione_1=row["score_opzione_1"].strip(),
                score_opzione_2=row["score_opzione_2"].strip(),
                score_opzione_3=row["score_opzione_3"].strip(),
                score_opzione_4=row["score_opzione_4"].strip(),
                scelta_predefinita=row["scelta_predefinita"].strip(),
                note=row["note"].strip(),
            )
        )
    out.sort(key=lambda r: r.slot_global_id)
    return out


# ---------------------------------------------------------------------------
# Consistency checks
# ---------------------------------------------------------------------------


def validate_review_inputs(
    recommendations: List[RecommendationRecord],
    review_options: List[ReviewOptionRecord],
) -> None:
    recommendation_ids_requiring_coverage = {
        r.slot_id for r in recommendations if r.necessita_copertura
    }
    review_ids = {r.slot_id for r in review_options}

    missing_in_review = sorted(recommendation_ids_requiring_coverage - review_ids)
    extra_in_review = sorted(review_ids - recommendation_ids_requiring_coverage)

    messages: List[str] = []

    if missing_in_review:
        messages.append(
            "These slots require coverage in raccomandazione_settimana.csv but are "
            "missing in review_options_per_slot.csv: " + ", ".join(missing_in_review)
        )
    if extra_in_review:
        messages.append(
            "These slots appear in review_options_per_slot.csv but do not require "
            "coverage in raccomandazione_settimana.csv: " + ", ".join(extra_in_review)
        )

    for row in review_options:
        base_human_options = [
            row.opzione_1.strip(),
            row.opzione_2.strip(),
            row.opzione_3.strip(),
            row.opzione_4.strip(),
        ]
        non_empty_human_options = [
            opt for opt in base_human_options if opt and opt != SCOPERTO_LABEL
        ]
        duplicates = {
            opt
            for opt in non_empty_human_options
            if non_empty_human_options.count(opt) > 1
        }
        if duplicates:
            messages.append(
                f"Slot {row.slot_id} contains duplicated human options: {sorted(duplicates)}"
            )

        allowed_choices = [opt for opt in base_human_options if opt] + SPECIAL_EVENT_LABELS
        if row.scelta_predefinita not in allowed_choices:
            messages.append(
                f"Slot {row.slot_id} has invalid scelta_predefinita "
                f"'{row.scelta_predefinita}'."
            )

    if messages:
        raise ValueError("\n".join(messages))


# ---------------------------------------------------------------------------
# Styling helpers
# ---------------------------------------------------------------------------

THIN_GREY = Side(style="thin", color="CFCFCF")
BORDER_ALL = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
SUBHEADER_FILL = PatternFill("solid", fgColor="D9EAF7")

FRANCELIZ_FILL = PatternFill("solid", fgColor="DDEBF7")
ASSIGNED_FILL = PatternFill("solid", fgColor="E2F0D9")
SCOPERTO_FILL = PatternFill("solid", fgColor="FCE4D6")
SPECIAL_EVENT_FILL = PatternFill("solid", fgColor="EADCF8")
EDITABLE_FILL = PatternFill("solid", fgColor="FFF2CC")
NOTE_FILL = PatternFill("solid", fgColor="FFF2CC")

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True)


def style_header_row(ws, row_idx: int) -> None:
    for cell in ws[row_idx]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER_ALL


def apply_table_borders(ws, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    for row in ws.iter_rows(
        min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col
    ):
        for cell in row:
            cell.border = BORDER_ALL
            if cell.row > min_row:
                cell.alignment = CENTER


def autosize_columns(ws, min_col: int = 1, max_col: int | None = None) -> None:
    max_col = max_col or ws.max_column
    for col_idx in range(min_col, max_col + 1):
        column_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in ws[column_letter]:
            try:
                cell_len = len(str(cell.value)) if cell.value is not None else 0
            except Exception:
                cell_len = 0
            max_len = max(max_len, cell_len)
        ws.column_dimensions[column_letter].width = min(max(max_len + 2, 10), 34)


# ---------------------------------------------------------------------------
# Workbook builders
# ---------------------------------------------------------------------------


def build_istruzioni_sheet(ws) -> None:
    ws.title = "Istruzioni"

    rows = [
        ("Workbook di revisione umana — Centralino (V3)",),
        ("",),
        ("Scopo", "Consentire al responsabile di centralino di rivedere il planning direttamente nel foglio panoramico settimanale."),
        ("Cosa modificare", "Modificare direttamente le celle gialle del foglio 'Vista_Preview'."),
        ("Come modificare", "Usare esclusivamente il menu a tendina presente nelle celle gialle."),
        ("Scelte possibili", "Ogni slot può essere assegnato a una delle persone proposte, a un evento speciale, oppure lasciato come SCOPERTO."),
        ("Eventi speciali", "Tertulia con Ospite, JUMP, Festeggiamento, Evento Speciale. Tutti condividono lo stesso colore."),
        ("Aggiornamento tecnico", "Il foglio 'Selezione_Umana' si aggiorna automaticamente per supportare la conferma del planning."),
        ("Passo successivo", "Dopo la revisione, salvare il file ed eseguire Centralino_ConfermaEReport.exe."),
    ]

    for row in rows:
        ws.append(row)

    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].fill = SUBHEADER_FILL
    ws["A1"].alignment = LEFT_WRAP
    ws.merge_cells("A1:B1")

    for row_idx in range(3, ws.max_row + 1):
        ws[f"A{row_idx}"].font = Font(bold=True)
        ws[f"A{row_idx}"].fill = NOTE_FILL
        ws[f"A{row_idx}"].alignment = LEFT_WRAP
        ws[f"B{row_idx}"].alignment = LEFT_WRAP
        ws[f"A{row_idx}"].border = BORDER_ALL
        ws[f"B{row_idx}"].border = BORDER_ALL

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 95
    ws.freeze_panes = "A3"


def build_support_sheet(
    wb: Workbook,
    review_options: List[ReviewOptionRecord],
) -> Dict[str, str]:
    ws = wb.create_sheet(title="Supporto_Opzioni")
    ws.append(
        [
            "slot_id",
            "opzione_1",
            "opzione_2",
            "opzione_3",
            "evento_1",
            "evento_2",
            "evento_3",
            "evento_4",
            "opzione_finale",
            "score_opzione_1",
            "score_opzione_2",
            "score_opzione_3",
            "score_opzione_4",
        ]
    )
    style_header_row(ws, 1)

    named_ranges_by_slot: Dict[str, str] = {}

    for row_idx, row in enumerate(review_options, start=2):
        human_options = [
            row.opzione_1,
            row.opzione_2,
            row.opzione_3,
        ]
        human_options = [opt for opt in human_options if opt and opt != SCOPERTO_LABEL]

        compact_options = human_options + SPECIAL_EVENT_LABELS + [SCOPERTO_LABEL]

        support_values = [row.slot_id] + compact_options
        while len(support_values) < 9:
            support_values.append("")

        support_values += [
            row.score_opzione_1,
            row.score_opzione_2,
            row.score_opzione_3,
            row.score_opzione_4,
        ]
        ws.append(support_values)

        range_name = f"slot_options_{row_idx}"
        last_option_col = get_column_letter(1 + len(compact_options))
        attr_text = f"'Supporto_Opzioni'!$B${row_idx}:${last_option_col}${row_idx}"
        wb.defined_names.add(DefinedName(range_name, attr_text=attr_text))
        named_ranges_by_slot[row.slot_id] = range_name

    apply_table_borders(ws, 1, ws.max_row, 1, ws.max_column)
    autosize_columns(ws)
    ws.sheet_state = "hidden"
    return named_ranges_by_slot


def _time_slot_key(record: RecommendationRecord) -> Tuple[str, str]:
    return (record.ora_inizio, record.ora_fine)


def _time_slot_label(key: Tuple[str, str]) -> str:
    return f"{key[0]} - {key[1]}"


def _sorted_day_names(recommendations: List[RecommendationRecord]) -> List[str]:
    days = sorted(
        {r.giorno for r in recommendations},
        key=lambda d: DAY_ORDER_FALLBACK.get(d, 999),
    )
    return days


def _sorted_time_keys(recommendations: List[RecommendationRecord]) -> List[Tuple[str, str]]:
    unique = {_time_slot_key(r) for r in recommendations}
    return sorted(unique, key=lambda t: (t[0], t[1]))


def build_preview_sheet(
    wb: Workbook,
    recommendations: List[RecommendationRecord],
    review_options_by_slot: Dict[str, ReviewOptionRecord],
    named_ranges_by_slot: Dict[str, str],
) -> Tuple[object, Dict[str, str]]:
    ws = wb.active
    ws.title = "Vista_Preview"

    day_names = _sorted_day_names(recommendations)
    time_keys = _sorted_time_keys(recommendations)
    rec_by_day_time = {
        (r.giorno, r.ora_inizio, r.ora_fine): r for r in recommendations
    }

    slot_to_preview_ref: Dict[str, str] = {}

    ws["A1"] = "Centralino — Revisione umana diretta nel planning"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].fill = SUBHEADER_FILL
    ws["A1"].alignment = CENTER
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=1 + len(day_names))

    ws["A2"] = "Orario"
    for idx, day in enumerate(day_names, start=2):
        ws.cell(row=2, column=idx, value=day)

    style_header_row(ws, 2)

    for row_idx, time_key in enumerate(time_keys, start=3):
        ws.cell(row=row_idx, column=1, value=_time_slot_label(time_key))
        ws.cell(row=row_idx, column=1).fill = SUBHEADER_FILL
        ws.cell(row=row_idx, column=1).font = Font(bold=True)
        ws.cell(row=row_idx, column=1).alignment = CENTER
        ws.cell(row=row_idx, column=1).border = BORDER_ALL

        for col_idx, day in enumerate(day_names, start=2):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.alignment = CENTER
            cell.border = BORDER_ALL

            record = rec_by_day_time.get((day, time_key[0], time_key[1]))
            if record is None:
                cell.value = ""
                continue

            if record.coperto_da_franceliz:
                cell.value = FRANCELIZ_LABEL
                cell.fill = FRANCELIZ_FILL
                continue

            if record.necessita_copertura:
                review_row = review_options_by_slot[record.slot_id]
                cell.value = review_row.scelta_predefinita or review_row.opzione_1 or SCOPERTO_LABEL
                cell.fill = EDITABLE_FILL
                range_name = named_ranges_by_slot[record.slot_id]
                dv = DataValidation(
                    type="list",
                    formula1=f"={range_name}",
                    allow_blank=False,
                    showErrorMessage=True,
                    errorTitle="Scelta non valida",
                    error="Scegli solo una delle opzioni proposte per questo slot.",
                    promptTitle="Scelta finale",
                    prompt="Usa il menu a tendina direttamente nella griglia.",
                )
                ws.add_data_validation(dv)
                dv.add(cell)
                slot_to_preview_ref[record.slot_id] = f"'{ws.title}'!{cell.coordinate}"
            else:
                # Defensive fallback
                cell.value = record.stato_slot or ""
                if str(cell.value).strip().upper() == FRANCELIZ_LABEL:
                    cell.fill = FRANCELIZ_FILL

    # Conditional formatting for dynamic colors
    data_start_row = 3
    data_end_row = ws.max_row
    data_start_col = 2
    data_end_col = 1 + len(day_names)
    grid_range = (
        f"{get_column_letter(data_start_col)}{data_start_row}:"
        f"{get_column_letter(data_end_col)}{data_end_row}"
    )

    # FRANCELIZ
    ws.conditional_formatting.add(
        grid_range,
        FormulaRule(
            formula=[f'{get_column_letter(data_start_col)}{data_start_row}="{FRANCELIZ_LABEL}"'],
            stopIfTrue=False,
            fill=FRANCELIZ_FILL,
        ),
    )
    # SCOPERTO
    ws.conditional_formatting.add(
        grid_range,
        FormulaRule(
            formula=[f'{get_column_letter(data_start_col)}{data_start_row}="{SCOPERTO_LABEL}"'],
            stopIfTrue=False,
            fill=SCOPERTO_FILL,
        ),
    )
    # Special events
    for label in SPECIAL_EVENT_LABELS:
        ws.conditional_formatting.add(
            grid_range,
            FormulaRule(
                formula=[f'{get_column_letter(data_start_col)}{data_start_row}="{label}"'],
                stopIfTrue=False,
                fill=SPECIAL_EVENT_FILL,
            ),
        )

    ws.freeze_panes = "B3"
    ws.row_dimensions[1].height = 24
    ws.column_dimensions["A"].width = 17
    for idx in range(2, 2 + len(day_names)):
        ws.column_dimensions[get_column_letter(idx)].width = 22

    return ws, slot_to_preview_ref


def build_selection_sheet(
    wb: Workbook,
    review_options: List[ReviewOptionRecord],
    slot_to_preview_ref: Dict[str, str],
) -> None:
    ws = wb.create_sheet(title="Selezione_Umana")
    ws.append(SELECTION_HEADERS)
    style_header_row(ws, 1)

    for row_idx, row in enumerate(review_options, start=2):
        preview_ref = slot_to_preview_ref.get(row.slot_id, "")
        selection_formula = f"={preview_ref}" if preview_ref else row.scelta_predefinita

        ws.append(
            [
                row.slot_global_id,
                row.slot_id,
                row.giorno,
                row.ora_inizio,
                row.ora_fine,
                row.durata_min,
                row.opzione_1,
                row.score_opzione_1,
                row.opzione_2,
                row.score_opzione_2,
                row.opzione_3,
                row.score_opzione_3,
                row.opzione_4,
                selection_formula,
                row.note,
                SPECIAL_EVENT_LABELS[0],
                SPECIAL_EVENT_LABELS[1],
                SPECIAL_EVENT_LABELS[2],
                SPECIAL_EVENT_LABELS[3],
                preview_ref,
            ]
        )

        # Highlight mirrored choice cell
        ws[f"{SCELTA_FINALE_COL_LETTER}{row_idx}"].fill = NOTE_FILL
        ws[f"{SCELTA_FINALE_COL_LETTER}{row_idx}"].number_format = "@"

    apply_table_borders(ws, 1, ws.max_row, 1, ws.max_column)
    autosize_columns(ws)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    ws.sheet_state = "hidden"


def build_workbook(
    recommendations: List[RecommendationRecord],
    review_options: List[ReviewOptionRecord],
    output_xlsx: str | Path,
) -> None:
    wb = Workbook()

    # Force Excel recalculation on open/save to keep mirrored sheets synchronized
    wb.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)

    build_istruzioni_sheet(wb.create_sheet(title="Istruzioni"))
    named_ranges_by_slot = build_support_sheet(wb, review_options)
    review_options_by_slot = {r.slot_id: r for r in review_options}
    preview_ws, slot_to_preview_ref = build_preview_sheet(
        wb,
        recommendations,
        review_options_by_slot,
        named_ranges_by_slot,
    )
    build_selection_sheet(wb, review_options, slot_to_preview_ref)

    # Move preview to first position, then instructions, then hidden technical sheets
    wb._sheets.remove(preview_ws)
    wb._sheets.insert(0, preview_ws)

    output_xlsx = Path(output_xlsx)
    output_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_xlsx)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Build the Centralino human-review workbook (V3)."
    )
    parser.add_argument(
        "--recommendation-csv",
        required=True,
        help="Path to raccomandazione_settimana.csv",
    )
    parser.add_argument(
        "--review-options-csv",
        required=True,
        help="Path to review_options_per_slot.csv",
    )
    parser.add_argument(
        "--output-xlsx",
        required=True,
        help="Path to the output review workbook (.xlsx)",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    recommendations = load_recommendations(args.recommendation_csv)
    review_options = load_review_options(args.review_options_csv)
    validate_review_inputs(recommendations, review_options)
    build_workbook(recommendations, review_options, args.output_xlsx)
    print(f"Review workbook created: {args.output_xlsx}")


if __name__ == "__main__":
    main()
