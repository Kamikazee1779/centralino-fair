from __future__ import annotations

"""Generate the final polished weekly Centralino report workbook (V2).

This script belongs to the *post-confirmation* phase of the pipeline.
It is intentionally separate from ``build_review_workbook.py``: the review
workbook is the human intervention surface, while this report workbook is the
clean final artifact to inspect/share after confirmation.

Inputs
------
- raccomandazione_settimana.csv         (from fairness_engine.py)
- applied_assignments.csv              (from conferma_settimana.py)
- people_summary_post_conferma.csv     (from conferma_settimana.py)
- review_selections_snapshot.csv       (optional, from conferma_settimana.py)

Output
------
An Excel workbook with:
1. a polished weekly assignments matrix by day/time,
2. a dashboard with relevant weekly charts,
3. raw sheets for auditability.
"""

from collections import defaultdict
from pathlib import Path
import argparse
import csv
from typing import Iterable, Any

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter

DAY_ORDER = ["Lunedì", "Martedì", "Mercoledì", "Giovedì", "Venerdì", "Sabato", "Domenica"]
DAY_INDEX = {day: idx for idx, day in enumerate(DAY_ORDER)}

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
SUBHEADER_FILL = PatternFill("solid", fgColor="D9EAF7")
GRID_HEADER_FILL = PatternFill("solid", fgColor="F4B400")
FRANCELIZ_FILL = PatternFill("solid", fgColor="D9EAD3")
UNCOVERED_FILL = PatternFill("solid", fgColor="F4CCCC")
ASSIGNED_FILL = PatternFill("solid", fgColor="D9EAF7")
SCOPERTO_FILL = PatternFill("solid", fgColor="FCE5CD")
THIN_GRAY = Side(style="thin", color="B7B7B7")
BORDER = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)


def read_csv(path: str | Path) -> list[dict[str, str]]:
    with Path(path).open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def parse_bool(value: Any) -> bool:
    if value is None:
        return False
    return str(value).strip().lower() in {"true", "1", "yes", "y", "si", "sì"}


def parse_int(value: Any, default: int = 0) -> int:
    try:
        return int(float(str(value).strip()))
    except Exception:
        return default


def autosize_sheet(ws, extra: int = 2) -> None:
    widths: dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            value = str(cell.value)
            widths[cell.column] = max(widths.get(cell.column, 0), len(value))
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = min(width + extra, 40)


def style_header_row(ws, row_idx: int = 1, fill=HEADER_FILL, font_color: str = "FFFFFF") -> None:
    for cell in ws[row_idx]:
        if cell.value is None:
            continue
        cell.fill = fill
        cell.font = Font(color=font_color, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER


def write_raw_sheet(ws, rows: list[dict[str, Any]], title_fill=HEADER_FILL) -> None:
    if not rows:
        ws["A1"] = "No data"
        return
    headers = list(rows[0].keys())
    ws.append(headers)
    for row in rows:
        ws.append([row.get(h, "") for h in headers])
    style_header_row(ws, 1, fill=title_fill)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = BORDER
    autosize_sheet(ws)
    ws.freeze_panes = "A2"


def slot_sort_key(row: dict[str, str]):
    giorno = row.get("giorno", "")
    start = row.get("ora_inizio", "")
    end = row.get("ora_fine", "")
    return (DAY_INDEX.get(giorno, 999), start, end, row.get("slot_id", ""))


def build_week_matrix(
    recommendation_rows: list[dict[str, str]],
    applied_rows: list[dict[str, str]],
) -> tuple[list[str], dict[str, dict[str, tuple[str, str]]]]:
    """Build a day/time matrix with the final post-confirmation state.

    Status codes returned per cell:
    - "franceliz"
    - "assigned"
    - "uncovered"
    """
    applied_by_slot = {row["slot_id"]: row for row in applied_rows}
    sorted_recommendations = sorted(recommendation_rows, key=slot_sort_key)

    time_ranges: list[str] = []
    seen_ranges: set[str] = set()
    matrix: dict[str, dict[str, tuple[str, str]]] = defaultdict(dict)

    for row in sorted_recommendations:
        day = row["giorno"]
        start = row["ora_inizio"]
        end = row["ora_fine"]
        slot_id = row["slot_id"]
        time_label = f"{start} - {end}"

        if time_label not in seen_ranges:
            seen_ranges.add(time_label)
            time_ranges.append(time_label)

        if parse_bool(row.get("coperto_da_franceliz", "")):
            value, status = "FRANCELIZ", "franceliz"
        else:
            applied = applied_by_slot.get(slot_id)
            final_name = (applied or {}).get("assegnato_finale", "").strip()
            if final_name:
                value, status = final_name, "assigned"
            else:
                value, status = "SCOPERTO", "uncovered"

        matrix[time_label][day] = (value, status)

    return time_ranges, matrix


def create_week_sheet(ws, recommendation_rows, applied_rows) -> None:
    time_ranges, matrix = build_week_matrix(recommendation_rows, applied_rows)

    ws["A1"] = "Turni applicati — Vista settimanale finale"
    ws["A1"].fill = HEADER_FILL
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="center")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)

    ws.append([])
    headers = ["Fascia oraria"] + DAY_ORDER
    ws.append(headers)
    for cell in ws[3]:
        cell.fill = GRID_HEADER_FILL
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER

    current_row = 4
    for time_label in time_ranges:
        label_cell = ws.cell(current_row, 1, time_label)
        label_cell.font = Font(bold=True)
        label_cell.fill = SUBHEADER_FILL
        label_cell.border = BORDER

        for col_idx, day in enumerate(DAY_ORDER, start=2):
            value, status = matrix.get(time_label, {}).get(day, ("", ""))
            cell = ws.cell(current_row, col_idx, value)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER
            if status == "franceliz":
                cell.fill = FRANCELIZ_FILL
            elif status == "assigned":
                cell.fill = ASSIGNED_FILL
            elif status == "uncovered":
                cell.fill = UNCOVERED_FILL
        current_row += 1

    ws.freeze_panes = "B4"
    autosize_sheet(ws, extra=4)
    ws.column_dimensions["A"].width = 18
    for col in range(2, 9):
        ws.column_dimensions[get_column_letter(col)].width = 22



def create_dashboard(ws, recommendation_rows, applied_rows, people_rows) -> None:
    total_slots = len(recommendation_rows)
    franceliz_slots = sum(1 for r in recommendation_rows if parse_bool(r.get("coperto_da_franceliz", "")))
    assigned_slots = sum(1 for r in applied_rows if (r.get("assegnato_finale", "") or "").strip())
    uncovered_slots = total_slots - franceliz_slots - assigned_slots

    minutes_by_day = defaultdict(int)
    for row in applied_rows:
        assigned = (row.get("assegnato_finale", "") or "").strip()
        if assigned:
            minutes_by_day[row["giorno"]] += parse_int(row.get("durata_min", 0))

    ws["A1"] = "Dashboard settimanale finale"
    ws["A1"].fill = HEADER_FILL
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="center")
    ws.merge_cells("A1:F1")

    metrics = [
        ("Slot totali", total_slots),
        ("Slot coperti da FRANCELIZ", franceliz_slots),
        ("Slot assegnati", assigned_slots),
        ("Slot scoperti", uncovered_slots),
    ]
    ws["A3"] = "KPI"
    ws["A3"].fill = SUBHEADER_FILL
    ws["A3"].font = Font(bold=True)
    for i, (label, value) in enumerate(metrics, start=4):
        ws.cell(i, 1, label)
        ws.cell(i, 2, value)
        ws.cell(i, 1).border = BORDER
        ws.cell(i, 2).border = BORDER

    ws["D3"] = "Distribuzione slot"
    ws["D3"].fill = SUBHEADER_FILL
    ws["D3"].font = Font(bold=True)
    status_table = [
        ("FRANCELIZ", franceliz_slots),
        ("Assegnati", assigned_slots),
        ("Scoperti", uncovered_slots),
    ]
    for i, (label, value) in enumerate(status_table, start=4):
        ws.cell(i, 4, label)
        ws.cell(i, 5, value)
        ws.cell(i, 4).border = BORDER
        ws.cell(i, 5).border = BORDER

    ws["A10"] = "Minuti assegnati per giorno"
    ws["A10"].fill = SUBHEADER_FILL
    ws["A10"].font = Font(bold=True)
    for i, day in enumerate(DAY_ORDER, start=11):
        ws.cell(i, 1, day)
        ws.cell(i, 2, minutes_by_day.get(day, 0))
        ws.cell(i, 1).border = BORDER
        ws.cell(i, 2).border = BORDER

    ws["D10"] = "Minuti assegnati per persona"
    ws["D10"].fill = SUBHEADER_FILL
    ws["D10"].font = Font(bold=True)
    chart_people = [r for r in people_rows if parse_int(r.get("minuti_aggiunti_settimana", 0)) > 0]
    chart_people.sort(key=lambda r: parse_int(r.get("minuti_aggiunti_settimana", 0)), reverse=True)
    for i, row in enumerate(chart_people, start=11):
        ws.cell(i, 4, row.get("nome", ""))
        ws.cell(i, 5, parse_int(row.get("minuti_aggiunti_settimana", 0)))
        ws.cell(i, 4).border = BORDER
        ws.cell(i, 5).border = BORDER

    pie = PieChart()
    pie.title = "Distribuzione slot"
    data = Reference(ws, min_col=5, min_row=4, max_row=6)
    labels = Reference(ws, min_col=4, min_row=4, max_row=6)
    pie.add_data(data, titles_from_data=False)
    pie.set_categories(labels)
    pie.height = 8
    pie.width = 10
    ws.add_chart(pie, "G3")

    bar_day = BarChart()
    bar_day.type = "bar"
    bar_day.style = 10
    bar_day.title = "Minuti assegnati per giorno"
    bar_day.y_axis.title = "Giorno"
    bar_day.x_axis.title = "Minuti"
    data = Reference(ws, min_col=2, min_row=11, max_row=17)
    labels = Reference(ws, min_col=1, min_row=11, max_row=17)
    bar_day.add_data(data, titles_from_data=False)
    bar_day.set_categories(labels)
    bar_day.height = 8
    bar_day.width = 12
    ws.add_chart(bar_day, "G20")

    max_people_row = 10 + max(len(chart_people), 1)
    bar_people = BarChart()
    bar_people.type = "bar"
    bar_people.style = 11
    bar_people.title = "Minuti assegnati per persona"
    bar_people.y_axis.title = "Persona"
    bar_people.x_axis.title = "Minuti"
    data = Reference(ws, min_col=5, min_row=11, max_row=max_people_row)
    labels = Reference(ws, min_col=4, min_row=11, max_row=max_people_row)
    bar_people.add_data(data, titles_from_data=False)
    bar_people.set_categories(labels)
    bar_people.height = 14
    bar_people.width = 12
    ws.add_chart(bar_people, "N3")

    autosize_sheet(ws, extra=3)
    for col in ["A", "D"]:
        ws.column_dimensions[col].width = 24
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["E"].width = 12


def generate_report(
    recommendation_csv: str | Path,
    applied_csv: str | Path,
    people_summary_csv: str | Path,
    output_xlsx: str | Path,
    review_selections_csv: str | Path | None = None,
) -> None:
    recommendation_rows = read_csv(recommendation_csv)
    applied_rows = read_csv(applied_csv)
    people_rows = read_csv(people_summary_csv)
    review_rows = read_csv(review_selections_csv) if review_selections_csv else []

    output_path = Path(output_xlsx)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    wb.remove(wb.active)

    ws_week = wb.create_sheet("Turni_Settimana")
    create_week_sheet(ws_week, recommendation_rows, applied_rows)

    ws_dash = wb.create_sheet("Dashboard")
    create_dashboard(ws_dash, recommendation_rows, applied_rows, people_rows)

    ws_applied = wb.create_sheet("Applied_Raw")
    write_raw_sheet(ws_applied, applied_rows)

    ws_people = wb.create_sheet("People_Raw")
    write_raw_sheet(ws_people, people_rows)

    ws_rec = wb.create_sheet("Raccomandazione_Raw")
    write_raw_sheet(ws_rec, recommendation_rows)

    if review_rows:
        ws_review = wb.create_sheet("Review_Raw")
        write_raw_sheet(ws_review, review_rows)

    wb.save(output_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate final Centralino weekly report workbook (V2)")
    parser.add_argument("--recommendation-csv", required=True)
    parser.add_argument("--applied-csv", required=True)
    parser.add_argument("--people-summary-csv", required=True)
    parser.add_argument("--output-xlsx", required=True)
    parser.add_argument("--review-selections-csv", required=False, default=None)
    args = parser.parse_args()

    generate_report(
        recommendation_csv=args.recommendation_csv,
        applied_csv=args.applied_csv,
        people_summary_csv=args.people_summary_csv,
        output_xlsx=args.output_xlsx,
        review_selections_csv=args.review_selections_csv,
    )


if __name__ == "__main__":
    main()
