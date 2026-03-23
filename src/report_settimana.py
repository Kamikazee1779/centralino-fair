
from __future__ import annotations

"""Build the final weekly Centralino report workbook (V3).

V3 goals
--------
1. Reflect the *confirmed* final weekly schedule, including:
   - real assignees
   - SCOPERTO
   - FRANCELIZ
   - special events
2. Keep the first worksheet as the authoritative visual schedule.
3. Produce a PDF of that first worksheet (best effort) when possible.
4. Preserve useful raw sheets for audit/debugging.

Design notes
------------
- The script stays intentionally compatible with the existing CSV pipeline.
- It consumes recommendation + applied assignments + people summary.
- It optionally includes the human review snapshot in a raw sheet.
- PDF export uses Excel automation on Windows when available.
"""

from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple
import argparse
import csv
import os
import sys

from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


SCOPERTO_LABEL = "SCOPERTO"
FRANCELIZ_LABEL = "FRANCELIZ"
SPECIAL_EVENT_LABELS = {
    "Tertulia con Ospite",
    "JUMP",
    "Festeggiamento",
    "Evento Speciale",
}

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

THIN_GREY = Side(style="thin", color="CFCFCF")
BORDER_ALL = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
SUBHEADER_FILL = PatternFill("solid", fgColor="D9EAF7")
FRANCELIZ_FILL = PatternFill("solid", fgColor="DDEBF7")
ASSIGNED_FILL = PatternFill("solid", fgColor="E2F0D9")
SCOPERTO_FILL = PatternFill("solid", fgColor="FCE4D6")
SPECIAL_EVENT_FILL = PatternFill("solid", fgColor="EADCF8")

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True)


@dataclass(frozen=True)
class RecommendationRow:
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
class AppliedRow:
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
# CSV helpers
# ---------------------------------------------------------------------------


def _read_csv(csv_path: str | Path) -> Tuple[List[dict], List[str]]:
    csv_path = Path(csv_path)
    if not csv_path.exists():
        raise FileNotFoundError(f"CSV not found: {csv_path}")
    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        rows = list(reader)
        fieldnames = list(reader.fieldnames or [])
    return rows, fieldnames


def _boolish(value: object) -> bool:
    return str(value).strip().lower() in {"1", "true", "vero", "yes", "si", "sì"}


def load_recommendations(csv_path: str | Path) -> List[RecommendationRow]:
    rows, fieldnames = _read_csv(csv_path)
    required = {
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
    missing = required - set(fieldnames)
    if missing:
        raise ValueError(f"Recommendation CSV missing columns: {sorted(missing)}")

    out: List[RecommendationRow] = []
    for row in rows:
        out.append(
            RecommendationRow(
                slot_global_id=int(row["slot_global_id"]),
                slot_id=row["slot_id"].strip(),
                giorno=row["giorno"].strip(),
                ora_inizio=row["ora_inizio"].strip(),
                ora_fine=row["ora_fine"].strip(),
                durata_min=int(row["durata_min"]),
                coperto_da_franceliz=_boolish(row["coperto_da_franceliz"]),
                necessita_copertura=_boolish(row["necessita_copertura"]),
                stato_slot=row["stato_slot"].strip(),
                scelta_predefinita=row["scelta_predefinita"].strip(),
            )
        )
    out.sort(key=lambda r: r.slot_global_id)
    return out


def load_applied_assignments(csv_path: str | Path) -> Dict[str, AppliedRow]:
    rows, fieldnames = _read_csv(csv_path)
    required = {
        "slot_id",
        "giorno",
        "ora_inizio",
        "ora_fine",
        "durata_min",
        "raccomandato",
        "assegnato_finale",
        "tipo_conferma",
        "note",
    }
    missing = required - set(fieldnames)
    if missing:
        raise ValueError(f"Applied assignments CSV missing columns: {sorted(missing)}")

    out: Dict[str, AppliedRow] = {}
    for row in rows:
        slot_id = row["slot_id"].strip()
        if slot_id in out:
            raise ValueError(f"Duplicate slot_id in applied_assignments.csv: {slot_id}")
        out[slot_id] = AppliedRow(
            slot_id=slot_id,
            giorno=row["giorno"].strip(),
            ora_inizio=row["ora_inizio"].strip(),
            ora_fine=row["ora_fine"].strip(),
            durata_min=int(row["durata_min"]),
            raccomandato=row["raccomandato"].strip(),
            assegnato_finale=row["assegnato_finale"].strip(),
            tipo_conferma=row["tipo_conferma"].strip(),
            note=row["note"].strip(),
        )
    return out


# ---------------------------------------------------------------------------
# Validation and final schedule materialization
# ---------------------------------------------------------------------------


def validate_and_build_final_assignments(
    recommendations: List[RecommendationRow],
    applied_by_slot: Dict[str, AppliedRow],
) -> Dict[str, str]:
    """Return final display value by slot_id after validating consistency."""
    final_value_by_slot: Dict[str, str] = {}

    recommendation_slot_ids = {r.slot_id for r in recommendations}
    extra_applied = sorted(set(applied_by_slot) - recommendation_slot_ids)
    if extra_applied:
        raise ValueError(
            "applied_assignments.csv contains slot_ids not present in raccomandazione_settimana.csv: "
            + ", ".join(extra_applied)
        )

    errors: List[str] = []
    for rec in recommendations:
        if rec.coperto_da_franceliz:
            final_value_by_slot[rec.slot_id] = FRANCELIZ_LABEL
            continue

        if rec.necessita_copertura:
            if rec.slot_id not in applied_by_slot:
                errors.append(
                    f"Slot '{rec.slot_id}' requires coverage but is missing in applied_assignments.csv."
                )
                continue

            applied = applied_by_slot[rec.slot_id]
            final_value = applied.assegnato_finale
            if not final_value:
                errors.append(f"Slot '{rec.slot_id}' has blank assegnato_finale.")
                continue

            final_value_by_slot[rec.slot_id] = final_value
        else:
            # Defensive fallback for future slot states
            final_value_by_slot[rec.slot_id] = rec.stato_slot or ""

    if errors:
        raise ValueError("\n".join(errors))

    return final_value_by_slot


# ---------------------------------------------------------------------------
# Styling helpers
# ---------------------------------------------------------------------------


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


def autosize_columns(ws, min_col: int = 1, max_col: Optional[int] = None) -> None:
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


def fill_for_value(value: str) -> PatternFill:
    if value == FRANCELIZ_LABEL:
        return FRANCELIZ_FILL
    if value == SCOPERTO_LABEL:
        return SCOPERTO_FILL
    if value in SPECIAL_EVENT_LABELS:
        return SPECIAL_EVENT_FILL
    if value:
        return ASSIGNED_FILL
    return PatternFill(fill_type=None)


# ---------------------------------------------------------------------------
# Sheet builders
# ---------------------------------------------------------------------------


def _sorted_day_names(recommendations: List[RecommendationRow]) -> List[str]:
    return sorted(
        {r.giorno for r in recommendations},
        key=lambda d: DAY_ORDER_FALLBACK.get(d, 999),
    )


def _sorted_time_keys(recommendations: List[RecommendationRow]) -> List[Tuple[str, str]]:
    keys = {(r.ora_inizio, r.ora_fine) for r in recommendations}
    return sorted(keys, key=lambda x: (x[0], x[1]))


def _time_label(key: Tuple[str, str]) -> str:
    return f"{key[0]} - {key[1]}"


def build_schedule_sheet(
    wb: Workbook,
    recommendations: List[RecommendationRow],
    final_value_by_slot: Dict[str, str],
) -> None:
    ws = wb.active
    ws.title = "Turni_Settimana"

    day_names = _sorted_day_names(recommendations)
    time_keys = _sorted_time_keys(recommendations)
    rec_by_day_time = {(r.giorno, r.ora_inizio, r.ora_fine): r for r in recommendations}

    ws["A1"] = "Centralino — Orario finale confermato"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].fill = SUBHEADER_FILL
    ws["A1"].alignment = CENTER
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=1 + len(day_names))

    ws["A2"] = "Orario"
    for idx, day in enumerate(day_names, start=2):
        ws.cell(row=2, column=idx, value=day)
    style_header_row(ws, 2)

    for row_idx, time_key in enumerate(time_keys, start=3):
        left = ws.cell(row=row_idx, column=1, value=_time_label(time_key))
        left.fill = SUBHEADER_FILL
        left.font = Font(bold=True)
        left.alignment = CENTER
        left.border = BORDER_ALL

        for col_idx, day in enumerate(day_names, start=2):
            cell = ws.cell(row=row_idx, column=col_idx)
            rec = rec_by_day_time.get((day, time_key[0], time_key[1]))
            if not rec:
                cell.value = ""
            else:
                final_value = final_value_by_slot.get(rec.slot_id, "")
                cell.value = final_value
                cell.fill = fill_for_value(final_value)
            cell.alignment = CENTER
            cell.border = BORDER_ALL

    ws.freeze_panes = "B3"
    ws.row_dimensions[1].height = 24
    ws.column_dimensions["A"].width = 17
    for idx in range(2, 2 + len(day_names)):
        ws.column_dimensions[get_column_letter(idx)].width = 22

    # Page setup so PDF export focuses on this view nicely
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_view.showGridLines = False
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4


def build_dashboard_sheet(
    wb: Workbook,
    recommendations: List[RecommendationRow],
    final_value_by_slot: Dict[str, str],
    people_summary_csv: str | Path,
) -> None:
    ws = wb.create_sheet(title="Dashboard")

    # Summary counts
    total_slots = len(recommendations)
    human_assigned = sum(
        1
        for value in final_value_by_slot.values()
        if value
        and value not in {FRANCELIZ_LABEL, SCOPERTO_LABEL}
        and value not in SPECIAL_EVENT_LABELS
    )
    scoperti = sum(1 for value in final_value_by_slot.values() if value == SCOPERTO_LABEL)
    franceliz = sum(1 for value in final_value_by_slot.values() if value == FRANCELIZ_LABEL)
    special_events = sum(1 for value in final_value_by_slot.values() if value in SPECIAL_EVENT_LABELS)

    ws["A1"] = "Dashboard settimanale"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].fill = SUBHEADER_FILL
    ws["A1"].alignment = LEFT_WRAP

    ws["A3"] = "Distribuzione slot"
    ws["A3"].font = Font(bold=True)
    ws["A4"] = "Assegnati"
    ws["B4"] = human_assigned
    ws["A5"] = "FRANCELIZ"
    ws["B5"] = franceliz
    ws["A6"] = "Eventi speciali"
    ws["B6"] = special_events
    ws["A7"] = "Scoperti"
    ws["B7"] = scoperti
    ws["A8"] = "Totale"
    ws["B8"] = total_slots

    # Minutes by day
    ws["D3"] = "Minuti per giorno"
    ws["D3"].font = Font(bold=True)
    minutes_by_day: Dict[str, int] = {}
    for rec in recommendations:
        value = final_value_by_slot.get(rec.slot_id, "")
        if value and value != FRANCELIZ_LABEL:
            minutes_by_day.setdefault(rec.giorno, 0)
            minutes_by_day[rec.giorno] += rec.durata_min
    row = 4
    for day in sorted(minutes_by_day, key=lambda d: DAY_ORDER_FALLBACK.get(d, 999)):
        ws[f"D{row}"] = day
        ws[f"E{row}"] = minutes_by_day[day]
        row += 1

    # Minutes by person from post-conferma summary
    ws["G3"] = "Minuti per persona"
    ws["G3"].font = Font(bold=True)
    people_rows, people_fields = _read_csv(people_summary_csv)
    if {"nome", "minuti_aggiunti_settimana"} <= set(people_fields):
        row = 4
        sorted_people = sorted(
            (
                (r["nome"].strip(), int(r["minuti_aggiunti_settimana"]))
                for r in people_rows
                if int(r["minuti_aggiunti_settimana"]) > 0
            ),
            key=lambda x: (-x[1], x[0]),
        )
        for name, minutes in sorted_people:
            ws[f"G{row}"] = name
            ws[f"H{row}"] = minutes
            row += 1

    # Charts
    pie = PieChart()
    pie.title = "Distribuzione slot"
    labels = Reference(ws, min_col=1, min_row=4, max_row=7)
    data = Reference(ws, min_col=2, min_row=3, max_row=7)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(labels)
    pie.height = 7
    pie.width = 8
    ws.add_chart(pie, "A10")

    bar_day = BarChart()
    bar_day.type = "col"
    bar_day.style = 10
    bar_day.title = "Minuti per giorno"
    bar_day.y_axis.title = "Minuti"
    day_end_row = max(4, 3 + len(minutes_by_day))
    if day_end_row >= 4:
        data = Reference(ws, min_col=5, min_row=3, max_row=day_end_row)
        cats = Reference(ws, min_col=4, min_row=4, max_row=day_end_row)
        bar_day.add_data(data, titles_from_data=True)
        bar_day.set_categories(cats)
        bar_day.height = 7
        bar_day.width = 11
        ws.add_chart(bar_day, "D10")

    bar_people = BarChart()
    bar_people.type = "bar"
    bar_people.style = 10
    bar_people.title = "Minuti per persona"
    bar_people.x_axis.title = "Minuti"
    people_end_row = ws.max_row
    if people_end_row >= 4 and ws["H4"].value is not None:
        data = Reference(ws, min_col=8, min_row=3, max_row=people_end_row)
        cats = Reference(ws, min_col=7, min_row=4, max_row=people_end_row)
        bar_people.add_data(data, titles_from_data=True)
        bar_people.set_categories(cats)
        bar_people.height = 10
        bar_people.width = 11
        ws.add_chart(bar_people, "G10")

    autosize_columns(ws)


def write_raw_sheet_from_csv(wb: Workbook, title: str, csv_path: str | Path) -> None:
    rows, fieldnames = _read_csv(csv_path)
    ws = wb.create_sheet(title=title)
    ws.append(fieldnames)
    style_header_row(ws, 1)
    for row in rows:
        ws.append([row.get(field, "") for field in fieldnames])
    apply_table_borders(ws, 1, ws.max_row, 1, ws.max_column)
    autosize_columns(ws)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"


# ---------------------------------------------------------------------------
# PDF export
# ---------------------------------------------------------------------------


def export_first_sheet_to_pdf_best_effort(xlsx_path: str | Path, pdf_path: str | Path) -> bool:
    """Best-effort export of the first worksheet to PDF.

    Strategy:
    - Windows + Excel installed + pywin32 available -> export first sheet exactly via COM.
    - Otherwise return False and let caller continue without failing the pipeline.
    """
    xlsx_path = str(Path(xlsx_path).resolve())
    pdf_path = str(Path(pdf_path).resolve())

    if os.name != "nt":
        print("PDF export skipped: not running on Windows.")
        return False

    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except Exception:
        print(
            "PDF export skipped: pywin32 / Excel automation dependencies not available."
        )
        return False

    pythoncom.CoInitialize()
    excel = None
    workbook = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        workbook = excel.Workbooks.Open(xlsx_path)
        first_sheet = workbook.Worksheets(1)
        first_sheet.ExportAsFixedFormat(0, pdf_path)  # 0 = xlTypePDF
        return True
    except Exception as exc:
        print(f"PDF export skipped due to Excel automation error: {exc}")
        return False
    finally:
        try:
            if workbook is not None:
                workbook.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass
        try:
            import pythoncom  # type: ignore
            pythoncom.CoUninitialize()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Main API
# ---------------------------------------------------------------------------


def build_final_report_workbook(
    recommendation_csv: str | Path,
    applied_csv: str | Path,
    people_summary_csv: str | Path,
    output_xlsx: str | Path,
    review_selections_csv: str | Path | None = None,
    output_pdf: str | Path | None = None,
) -> None:
    recommendations = load_recommendations(recommendation_csv)
    applied_by_slot = load_applied_assignments(applied_csv)
    final_value_by_slot = validate_and_build_final_assignments(recommendations, applied_by_slot)

    wb = Workbook()
    build_schedule_sheet(wb, recommendations, final_value_by_slot)
    build_dashboard_sheet(wb, recommendations, final_value_by_slot, people_summary_csv)
    write_raw_sheet_from_csv(wb, "Applied_Raw", applied_csv)
    write_raw_sheet_from_csv(wb, "People_Raw", people_summary_csv)
    write_raw_sheet_from_csv(wb, "Raccomandazione_Raw", recommendation_csv)
    if review_selections_csv:
        write_raw_sheet_from_csv(wb, "Review_Raw", review_selections_csv)

    output_xlsx = Path(output_xlsx)
    output_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_xlsx)
    print(f"Final report workbook created: {output_xlsx}")

    if output_pdf is None:
        output_pdf = output_xlsx.with_suffix(".pdf")
    output_pdf = Path(output_pdf)
    output_pdf.parent.mkdir(parents=True, exist_ok=True)

    exported = export_first_sheet_to_pdf_best_effort(output_xlsx, output_pdf)
    if exported:
        print(f"Final report PDF created: {output_pdf}")
    else:
        print("Final report PDF was not generated (workbook still created successfully).")


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Build the final Centralino weekly report workbook (and PDF when possible)."
    )
    parser.add_argument(
        "--recommendation-csv",
        required=True,
        help="Path to raccomandazione_settimana.csv",
    )
    parser.add_argument(
        "--applied-csv",
        required=True,
        help="Path to applied_assignments.csv",
    )
    parser.add_argument(
        "--people-summary-csv",
        required=True,
        help="Path to people_summary_post_conferma.csv",
    )
    parser.add_argument(
        "--review-selections-csv",
        default=None,
        help="Optional path to review_selections_snapshot.csv",
    )
    parser.add_argument(
        "--output-xlsx",
        required=True,
        help="Path to the final report workbook (.xlsx)",
    )
    parser.add_argument(
        "--output-pdf",
        default=None,
        help="Optional path to the final report PDF. Defaults to sibling of output-xlsx.",
    )
    return parser


def main() -> None:
    parser = build_arg_parser()
    args = parser.parse_args()

    build_final_report_workbook(
        recommendation_csv=args.recommendation_csv,
        applied_csv=args.applied_csv,
        people_summary_csv=args.people_summary_csv,
        review_selections_csv=args.review_selections_csv,
        output_xlsx=args.output_xlsx,
        output_pdf=args.output_pdf,
    )


if __name__ == "__main__":
    main()
