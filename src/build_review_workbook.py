from __future__ import annotations

"""Build the human-review Excel workbook for Centralino weekly assignments.

V2.1 fixes an important UX bug from V2:
    - ``Vista_Preview`` is no longer a static snapshot;
    - for every slot that requires human coverage, the preview cell now points
      directly to ``Selezione_Umana!scelta_finale``;
    - conditional formatting is used so that colors also react to the updated
      selection after the human edits the workbook and saves it.

This means the coordinator can:
1. open ``review_settimana.xlsx``;
2. change dropdown choices in ``Selezione_Umana``;
3. immediately see the weekly visual preview update inside the same workbook.

The parser contract is unchanged. The fairness-engine contract is unchanged.
Only the review workbook builder evolves.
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
            "These slots require coverage in raccomandazione_settimana.csv but are missing in review_options_per_slot.csv: "
            + ", ".join(missing_in_review)
        )
    if extra_in_review:
        messages.append(
            "These slots appear in review_options_per_slot.csv but do not require coverage in raccomandazione_settimana.csv: "
            + ", ".join(extra_in_review)
        )

    for row in review_options:
        options = [row.opzione_1, row.opzione_2, row.opzione_3, row.opzione_4]
        if row.opzione_4 != SCOPERTO_LABEL:
            messages.append(
                f"Slot {row.slot_id} does not reserve opzione_4 for '{SCOPERTO_LABEL}'."
            )

        compact_valid_options = [opt for opt in options if opt]
        if row.scelta_predefinita not in compact_valid_options:
            messages.append(
                f"Slot {row.slot_id} has invalid scelta_predefinita '{row.scelta_predefinita}'."
            )

        non_empty_human_options = [opt for opt in options[:-1] if opt]
        duplicates = {opt for opt in non_empty_human_options if non_empty_human_options.count(opt) > 1}
        if duplicates:
            messages.append(
                f"Slot {row.slot_id} contains duplicated human options: {sorted(duplicates)}"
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
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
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
        ws.column_dimensions[column_letter].width = min(max(max_len + 2, 10), 30)


# ---------------------------------------------------------------------------
# Workbook builders
# ---------------------------------------------------------------------------


def build_istruzioni_sheet(ws) -> None:
    ws.title = "Istruzioni"
    rows = [
        ("Workbook di revisione umana — Centralino",),
        ("",),
        ("Scopo", "Consentire al responsabile di centralino di scegliere comodamente l'assegnazione finale tra opzioni già validate dal fairness engine."),
        ("Cosa modificare", "Solo la colonna 'scelta_finale' nel foglio 'Selezione_Umana'."),
        ("Come modificare", "Usare esclusivamente il menu a tendina. Non scrivere a mano nomi diversi da quelli proposti."),
        ("Opzioni disponibili", "Per ogni slot: raccomandato, alternativa 1, alternativa 2, oppure SCOPERTO."),
        ("Vista_Preview", "Si aggiorna automaticamente in base alle scelte nel foglio 'Selezione_Umana'. Se non si aggiorna subito, salvare il file e lasciare che Excel ricalcoli."),
        ("SCOPERTO", "Selezionarlo solo se si decide consapevolmente di lasciare lo slot senza copertura."),
        ("Note", "La colonna 'note' è opzionale e serve solo per commenti umani."),
        ("Passo successivo", "Dopo la revisione, salvare il file ed eseguire conferma_settimana.py sul workbook aggiornato."),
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



def build_support_sheet(wb: Workbook, review_options: List[ReviewOptionRecord]) -> Dict[str, str]:
    ws = wb.create_sheet(title="Supporto_Opzioni")
    ws.append([
        "slot_id",
        "opzione_1",
        "opzione_2",
        "opzione_3",
        "opzione_4",
        "score_opzione_1",
        "score_opzione_2",
        "score_opzione_3",
        "score_opzione_4",
    ])
    style_header_row(ws, 1)

    named_ranges_by_slot: Dict[str, str] = {}
    for row_idx, row in enumerate(review_options, start=2):
        compact_options = [opt for opt in [row.opzione_1, row.opzione_2, row.opzione_3, row.opzione_4] if opt]
        support_values = [row.slot_id] + compact_options
        while len(support_values) < 5:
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



def build_selection_sheet(
    wb: Workbook,
    review_options: List[ReviewOptionRecord],
    named_ranges_by_slot: Dict[str, str],
) -> Dict[str, int]:
    """Create Selezione_Umana and return slot_id -> worksheet row index.

    That mapping is the key ingredient for Vista_Preview V2.1: each preview cell
    can point directly to the corresponding scelta_finale cell in the selection
    sheet, instead of freezing a static textual snapshot.
    """
    ws = wb.create_sheet(title="Selezione_Umana")
    ws.append(SELECTION_HEADERS)
    style_header_row(ws, 1)

    dropdown_column_letter = get_column_letter(SELECTION_COLS["scelta_finale"])
    note_column_letter = get_column_letter(SELECTION_COLS["note"])
    slot_to_selection_row: Dict[str, int] = {}

    for row_idx, row in enumerate(review_options, start=2):
        ws.append([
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
            row.scelta_predefinita,
            row.note,
        ])

        selection_cell = f"{dropdown_column_letter}{row_idx}"
        note_cell = f"{note_column_letter}{row_idx}"
        range_name = named_ranges_by_slot[row.slot_id]
        dv = DataValidation(
            type="list",
            formula1=f"={range_name}",
            allow_blank=False,
            showErrorMessage=True,
            errorTitle="Selezione non valida",
            error="Scegli solo una delle opzioni proposte per questo slot.",
            promptTitle="Scelta finale",
            prompt="Usa il menu a tendina. Se necessario, scegli SCOPERTO.",
        )
        ws.add_data_validation(dv)
        dv.add(ws[selection_cell])

        ws[selection_cell].fill = NOTE_FILL
        ws[note_cell].fill = NOTE_FILL
        slot_to_selection_row[row.slot_id] = row_idx

    apply_table_borders(ws, 1, ws.max_row, 1, ws.max_column)
    autosize_columns(ws)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    return slot_to_selection_row



def _preview_formula_for_slot(record: RecommendationRecord, slot_to_selection_row: Dict[str, int]) -> str:
    """Return the Excel formula/value to place in Vista_Preview.

    Design choice:
    - FRANCELIZ-covered slots remain static labels because they are not editable;
    - slots that do not need coverage remain blank;
    - slots that need coverage point *directly* to Selezione_Umana!scelta_finale.

    This is the core V2.1 bugfix.
    """
    if record.coperto_da_franceliz:
        return FRANCELIZ_LABEL
    if not record.necessita_copertura:
        return ""

    selection_row = slot_to_selection_row.get(record.slot_id)
    if selection_row is None:
        raise KeyError(
            f"Preview requested dynamic formula for slot {record.slot_id}, but no matching row was found in Selezione_Umana."
        )
    return f"='Selezione_Umana'!${SCELTA_FINALE_COL_LETTER}${selection_row}"



def _apply_preview_conditional_formatting(ws, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    """Apply color rules that stay correct after the human edits selections.

    Static fills are not enough because formula results may change after the file
    has been generated. Conditional formatting lets Excel repaint the grid using
    the *current* value displayed in each preview cell.
    """
    start_col = get_column_letter(min_col)
    end_col = get_column_letter(max_col)
    data_range = f"{start_col}{min_row}:{end_col}{max_row}"

    franceliz_rule = FormulaRule(
        formula=[f'{start_col}{min_row}="{FRANCELIZ_LABEL}"'],
        stopIfTrue=True,
        fill=FRANCELIZ_FILL,
    )
    scoperto_rule = FormulaRule(
        formula=[f'{start_col}{min_row}="{SCOPERTO_LABEL}"'],
        stopIfTrue=True,
        fill=SCOPERTO_FILL,
    )
    assigned_rule = FormulaRule(
        formula=[f'AND({start_col}{min_row}<>"",{start_col}{min_row}<>"{FRANCELIZ_LABEL}",{start_col}{min_row}<>"{SCOPERTO_LABEL}")'],
        stopIfTrue=True,
        fill=ASSIGNED_FILL,
    )

    ws.conditional_formatting.add(data_range, franceliz_rule)
    ws.conditional_formatting.add(data_range, scoperto_rule)
    ws.conditional_formatting.add(data_range, assigned_rule)



def build_preview_sheet(
    wb: Workbook,
    recommendations: List[RecommendationRecord],
    slot_to_selection_row: Dict[str, int],
) -> None:
    ws = wb.create_sheet(title="Vista_Preview")

    ordered_days = []
    seen_days = set()
    for row in recommendations:
        if row.giorno not in seen_days:
            ordered_days.append(row.giorno)
            seen_days.add(row.giorno)
    ordered_days.sort(key=lambda d: DAY_ORDER_FALLBACK.get(d, 999))

    unique_time_bands: List[Tuple[str, str]] = []
    seen_bands = set()
    for row in recommendations:
        band = (row.ora_inizio, row.ora_fine)
        if band not in seen_bands:
            unique_time_bands.append(band)
            seen_bands.add(band)

    unique_time_bands.sort(key=lambda band: (band[0], band[1]))

    ws.cell(row=1, column=1, value="Fascia oraria")
    for idx, day in enumerate(ordered_days, start=2):
        ws.cell(row=1, column=idx, value=day)
    style_header_row(ws, 1)

    lookup: Dict[Tuple[str, str, str], RecommendationRecord] = {
        (r.giorno, r.ora_inizio, r.ora_fine): r for r in recommendations
    }

    for row_idx, band in enumerate(unique_time_bands, start=2):
        label = f"{band[0]} - {band[1]}"
        ws.cell(row=row_idx, column=1, value=label)
        ws.cell(row=row_idx, column=1).font = Font(bold=True)
        ws.cell(row=row_idx, column=1).fill = SUBHEADER_FILL
        ws.cell(row=row_idx, column=1).alignment = CENTER
        ws.cell(row=row_idx, column=1).border = BORDER_ALL

        for col_idx, day in enumerate(ordered_days, start=2):
            rec = lookup.get((day, band[0], band[1]))
            if rec is None:
                value = ""
            else:
                value = _preview_formula_for_slot(rec, slot_to_selection_row)
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = CENTER
            cell.border = BORDER_ALL

    apply_table_borders(ws, 1, ws.max_row, 1, ws.max_column)
    _apply_preview_conditional_formatting(ws, min_row=2, max_row=ws.max_row, min_col=2, max_col=ws.max_column)
    autosize_columns(ws)
    ws.freeze_panes = "B2"



def build_review_workbook(
    recommendation_csv: str | Path,
    review_options_csv: str | Path,
    output_xlsx: str | Path,
) -> None:
    recommendations = load_recommendations(recommendation_csv)
    review_options = load_review_options(review_options_csv)
    validate_review_inputs(recommendations, review_options)

    wb = Workbook()
    default_ws = wb.active
    build_istruzioni_sheet(default_ws)
    named_ranges_by_slot = build_support_sheet(wb, review_options)
    slot_to_selection_row = build_selection_sheet(wb, review_options, named_ranges_by_slot)
    build_preview_sheet(wb, recommendations, slot_to_selection_row)

    desired_order = [
        "Istruzioni",
        "Selezione_Umana",
        "Vista_Preview",
        "Supporto_Opzioni",
    ]
    wb._sheets = [wb[name] for name in desired_order]

    output_xlsx = Path(output_xlsx)
    output_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_xlsx)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Build the human-review Excel workbook from fairness-engine CSV outputs."
    )
    parser.add_argument(
        "--recommendation-csv",
        required=True,
        help="Path to raccomandazione_settimana.csv generated by fairness_engine.py",
    )
    parser.add_argument(
        "--review-options-csv",
        required=True,
        help="Path to review_options_per_slot.csv generated by fairness_engine.py",
    )
    parser.add_argument(
        "--output-xlsx",
        required=True,
        help="Path where the review workbook (.xlsx) should be written.",
    )
    return parser



def main() -> None:
    args = build_arg_parser().parse_args()
    build_review_workbook(
        recommendation_csv=args.recommendation_csv,
        review_options_csv=args.review_options_csv,
        output_xlsx=args.output_xlsx,
    )


if __name__ == "__main__":
    main()
