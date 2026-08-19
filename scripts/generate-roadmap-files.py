#!/usr/bin/env python3
"""Generate downloadable CSV, JSON, and Excel copies of the delivery roadmap."""
from __future__ import annotations

import csv
import json
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "downloads"

GROUPS = {
    "identity": "Identity & Payments",
    "platform": "Web & Platform",
    "content": "Content & Design",
    "ads": "Ads & Monetization",
    "production": "Production",
}

GROUP_COLORS = {
    "Identity & Payments": "0F766E",
    "Web & Platform": "4F46E5",
    "Content & Design": "C2410C",
    "Ads & Monetization": "BE123C",
    "Production": "1D4ED8",
}

TASKS = [
    {
        "id": "gbn-id",
        "name": "GBN ID",
        "group": "identity",
        "start": "2026-08-01",
        "end": "2026-08-31",
        "color": "#0F766E",
        "owner": "",
        "notes": "August only.",
    },
    {
        "id": "gbn-pay",
        "name": "GBN Payments (Donations & Subscriptions)",
        "group": "identity",
        "start": "2026-08-01",
        "end": "2026-09-30",
        "color": "#0E7490",
        "owner": "",
        "notes": "Donations and subscriptions.",
    },
    {
        "id": "web40",
        "name": "Web 4.0",
        "group": "platform",
        "start": "2026-08-01",
        "end": "2026-09-30",
        "color": "#4F46E5",
        "owner": "",
        "notes": "",
    },
    {
        "id": "articles-be",
        "name": "Articles / posts backend",
        "group": "platform",
        "start": "2026-08-01",
        "end": "2026-09-30",
        "color": "#6366F1",
        "owner": "",
        "notes": "",
    },
    {
        "id": "rm-be",
        "name": "RM backend",
        "group": "platform",
        "start": "2026-09-01",
        "end": "2026-09-30",
        "color": "#4338CA",
        "owner": "",
        "notes": "",
    },
    {
        "id": "article-tldr",
        "name": "Article Design TLDR",
        "group": "content",
        "start": "2026-09-01",
        "end": "2026-09-30",
        "color": "#C2410C",
        "owner": "",
        "notes": "",
    },
    {
        "id": "inshorts-rn",
        "name": "inshorts Design RN",
        "group": "content",
        "start": "2026-09-01",
        "end": "2026-09-30",
        "color": "#EA580C",
        "owner": "",
        "notes": "",
    },
    {
        "id": "ad-ui",
        "name": "Ad interface — App & Web",
        "group": "ads",
        "start": "2026-08-01",
        "end": "2026-09-30",
        "color": "#E11D48",
        "owner": "",
        "notes": "",
    },
    {
        "id": "video-ad",
        "name": "Video Player ad lite",
        "group": "ads",
        "start": "2026-09-01",
        "end": "2026-09-30",
        "color": "#9F1239",
        "owner": "",
        "notes": "",
    },
    {
        "id": "floor",
        "name": "Dynamic floor pricing",
        "group": "ads",
        "start": "2026-09-01",
        "end": "2026-09-30",
        "color": "#FB7185",
        "owner": "",
        "notes": "",
    },
    {
        "id": "mam",
        "name": "MAM Production",
        "group": "production",
        "start": "2026-09-01",
        "end": "2026-09-30",
        "color": "#2563EB",
        "owner": "",
        "notes": "",
    },
]


def parse_iso(value: str) -> date:
    y, m, d = (int(part) for part in value.split("-"))
    return date(y, m, d)


def week_starts() -> list[date]:
    start = date(2026, 8, 1)
    end = date(2026, 12, 31)
    weeks = []
    cursor = start
    while cursor <= end:
        weeks.append(cursor)
        cursor += timedelta(days=7)
    return weeks


def write_json() -> None:
    payload = {
        "title": "Delivery Timeline — August & September 2026",
        "committed_months": ["2026-08", "2026-09"],
        "tbd_from": "2026-10-01",
        "workstreams": [{"id": k, "name": v} for k, v in GROUPS.items()],
        "tasks": [
            {**task, "workstream": GROUPS[task["group"]]} for task in TASKS
        ],
    }
    (OUT / "delivery-roadmap-2026.json").write_text(
        json.dumps(payload, indent=2) + "\n", encoding="utf-8"
    )


def write_csv() -> None:
    path = OUT / "delivery-roadmap-2026.csv"
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(
            ["name", "workstream", "start", "end", "color", "owner", "notes"]
        )
        for task in TASKS:
            writer.writerow(
                [
                    task["name"],
                    GROUPS[task["group"]],
                    task["start"],
                    task["end"],
                    task["color"],
                    task["owner"],
                    task["notes"],
                ]
            )


def hex_fill(rgb: str) -> PatternFill:
    return PatternFill("solid", fgColor=rgb)


def write_xlsx() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Timeline"

    navy = "16324F"
    paper = "F4EEE6"
    sheet = "FFFCF7"
    line = "E7E0D6"
    tbd = "EDE6DB"
    white = "FFFFFF"
    thin = Border(
        left=Side(style="thin", color=line),
        right=Side(style="thin", color=line),
        top=Side(style="thin", color=line),
        bottom=Side(style="thin", color=line),
    )

    weeks = week_starts()
    first_week_col = 6  # F
    last_week_col = first_week_col + len(weeks) - 1

    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.print_title_rows = "1:5"
    ws.freeze_panes = "F6"
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    ws.merge_cells("A1:E1")
    ws["A1"] = "Delivery Timeline — August & September 2026"
    ws["A1"].font = Font(name="Calibri", size=20, bold=True, color=navy)
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:E2")
    ws["A2"] = (
        "Committed work is in August and September. "
        "October–December are shown for horizon only and are to be decided. "
        "Edit Start/End dates — the Gantt bars update automatically."
    )
    ws["A2"].font = Font(name="Calibri", size=11, color="57534E", italic=True)
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[2].height = 32

    headers = ["Initiative", "Workstream", "Start", "End", "Owner"]
    for col, label in enumerate(headers, 1):
        cell = ws.cell(3, col, label)
        cell.font = Font(name="Calibri", size=10, bold=True, color=white)
        cell.fill = hex_fill(navy)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Month band above weeks (row 3 continued / row 4)
    month_fills = {
        8: "DCEFEA",
        9: "DCEFEA",
        10: tbd,
        11: tbd,
        12: tbd,
    }
    month_font = {
        8: "1F4D45",
        9: "1F4D45",
        10: "8A8176",
        11: "8A8176",
        12: "8A8176",
    }

    # Row 3-4 month headers over week columns
    col = first_week_col
    while col <= last_week_col:
        month = weeks[col - first_week_col].month
        span = 0
        while (
            col + span <= last_week_col
            and weeks[col + span - first_week_col].month == month
        ):
            span += 1
        start_letter = get_column_letter(col)
        end_letter = get_column_letter(col + span - 1)
        ws.merge_cells(f"{start_letter}3:{end_letter}3")
        label = date(2026, month, 1).strftime("%B 2026")
        if month >= 10:
            label += "  ·  TBD"
        cell = ws[f"{start_letter}3"]
        cell.value = label
        cell.font = Font(name="Calibri", size=10, bold=True, color=month_font[month])
        cell.fill = hex_fill(month_fills[month])
        cell.alignment = Alignment(horizontal="center", vertical="center")
        for offset in range(span):
            week_cell = ws.cell(3, col + offset)
            week_cell.fill = hex_fill(month_fills[month])
            week_cell.border = thin
        col += span

    for i, week in enumerate(weeks):
        cell = ws.cell(4, first_week_col + i, week)
        cell.number_format = "d mmm"
        cell.font = Font(name="Calibri", size=8, color="78716C")
        cell.alignment = Alignment(horizontal="center", textRotation=90)
        cell.border = thin
        cell.fill = hex_fill(month_fills[week.month])
        ws.column_dimensions[get_column_letter(first_week_col + i)].width = 3.4
    ws.row_dimensions[3].height = 22
    ws.row_dimensions[4].height = 38

    for col, width in enumerate([36, 24, 13, 13, 16], 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    ws["A5"] = "Edit the yellow columns. Gantt fill follows Start/End. Oct–Dec stay TBD unless you extend a date."
    ws.merge_cells(f"A5:{get_column_letter(last_week_col)}5")
    ws["A5"].font = Font(name="Calibri", size=9, italic=True, color="9A6B3F")
    ws["A5"].fill = hex_fill("F8EFE3")

    first_task_row = 6
    for index, task in enumerate(TASKS):
        row = first_task_row + index
        workstream = GROUPS[task["group"]]
        ws.cell(row, 1, task["name"]).font = Font(name="Calibri", size=11, bold=True, color="1C1917")
        ws.cell(row, 2, workstream).font = Font(name="Calibri", size=10, color=GROUP_COLORS[workstream])
        start_cell = ws.cell(row, 3, parse_iso(task["start"]))
        end_cell = ws.cell(row, 4, parse_iso(task["end"]))
        start_cell.number_format = "DD MMM YYYY"
        end_cell.number_format = "DD MMM YYYY"
        start_cell.fill = hex_fill("FFF7D6")
        end_cell.fill = hex_fill("FFF7D6")
        ws.cell(row, 5, task["owner"] or "Unassigned")
        for col in range(1, 6):
            ws.cell(row, col).border = thin
            ws.cell(row, col).alignment = Alignment(vertical="center")
        for i, week in enumerate(weeks):
            cell = ws.cell(row, first_week_col + i)
            cell.border = thin
            if week.month >= 10:
                cell.fill = PatternFill("lightGray", fgColor="EDE6DB", bgColor="F7F1EA")
        ws.row_dimensions[row].height = 22

    last_task_row = first_task_row + len(TASKS) - 1
    gantt_range = (
        f"{get_column_letter(first_week_col)}{first_task_row}:"
        f"{get_column_letter(last_week_col)}{last_task_row}"
    )
    week_header = f"{get_column_letter(first_week_col)}$4"

    # Overlap: week start <= end AND week start + 6 >= start
    for workstream, color in GROUP_COLORS.items():
        formula = (
            f'AND($B{first_task_row}="{workstream}",'
            f"{week_header}<=$D{first_task_row},"
            f"{week_header}+6>=$C{first_task_row})"
        )
        ws.conditional_formatting.add(
            gantt_range,
            FormulaRule(formula=[formula], fill=hex_fill(color)),
        )

    legend_row = last_task_row + 2
    ws.cell(legend_row, 1, "Workstreams").font = Font(bold=True, color=navy)
    for i, (name, color) in enumerate(GROUP_COLORS.items()):
        cell = ws.cell(legend_row, 2 + i, name)
        cell.fill = hex_fill(color)
        cell.font = Font(color=white, bold=True, size=9)
        cell.alignment = Alignment(horizontal="center")
    tbd_cell = ws.cell(legend_row + 1, 1, "Oct–Dec hatching = to be decided (do not populate unless scoped).")
    tbd_cell.font = Font(italic=True, color="8A8176")
    ws.merge_cells(start_row=legend_row + 1, start_column=1, end_row=legend_row + 1, end_column=5)

    notes = wb.create_sheet("Notes")
    notes["A1"] = "How to edit"
    notes["A1"].font = Font(size=16, bold=True, color=navy)
    notes["A3"] = (
        "1. On the Timeline sheet, change Start and End (yellow cells). Bars recolor via conditional formatting.\n"
        "2. Keep October–December empty unless a date is actually decided.\n"
        "3. Import the CSV/JSON into the HTML roadmap (roadmap.html) if you want the interactive version to match.\n"
        "4. Print the Timeline sheet landscape on A3, or use the PDF in this folder."
    )
    notes["A3"].alignment = Alignment(wrap_text=True, vertical="top")
    notes.merge_cells("A3:F10")
    notes.column_dimensions["A"].width = 28
    notes.row_dimensions[3].height = 80

    # Hide unused columns a bit by setting print area
    ws.print_area = f"A1:{get_column_letter(last_week_col)}{legend_row + 2}"

    wb.save(OUT / "delivery-roadmap-2026.xlsx")


def main() -> None:
    OUT.mkdir(exist_ok=True)
    write_json()
    write_csv()
    write_xlsx()
    print(f"Wrote files in {OUT}")


if __name__ == "__main__":
    main()
