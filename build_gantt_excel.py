from __future__ import annotations

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


OUT_PATH = Path(r"D:\codex\gdm\PhD_Study_Gantt_Chart_2026_2029.xlsx")


def month_span(start: tuple[int, int], end: tuple[int, int]) -> int:
    sy, sm = start
    ey, em = end
    return (ey - sy) * 12 + (em - sm) + 1


def month_index(base_year: int, base_month: int, year: int, month: int) -> int:
    return (year - base_year) * 12 + (month - base_month)


def build_workbook() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Gantt Chart"

    start_year, start_month = 2026, 10
    total_months = 36

    # Colors
    navy = "17365D"
    teal = "2A9D8F"
    gold = "D4A017"
    light_fill = "F7F9FC"
    header_fill = "DCE6F1"
    bar_fill = "5B9BD5"
    border_color = "C8CDD3"
    white = "FFFFFF"

    thin = Side(style="thin", color=border_color)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Title
    ws.merge_cells("A1:AO1")
    ws["A1"] = "PhD Study Gantt Chart (October 2026 - September 2029)"
    ws["A1"].font = Font(name="Calibri", size=16, bold=True, color=white)
    ws["A1"].fill = PatternFill("solid", fgColor=navy)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    ws.merge_cells("A2:AO2")
    ws["A2"] = "Prepared in English. Update the Progress % column manually as the study advances."
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color=navy)
    ws["A2"].fill = PatternFill("solid", fgColor=light_fill)
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")

    # Legend
    ws["A3"] = "Legend"
    ws["A3"].font = Font(bold=True, color=navy)
    ws["B3"] = "Gantt task duration"
    ws["B3"].fill = PatternFill("solid", fgColor=bar_fill)
    ws["B3"].border = border
    ws["C3"] = "Progress bar in % column"
    ws["C3"].fill = PatternFill("solid", fgColor=light_fill)

    # Column headers
    ws["A5"] = "No."
    ws["B5"] = "Task / Milestone"
    ws["C5"] = "Start"
    ws["D5"] = "End"
    ws["E5"] = "Duration (Months)"
    ws["F5"] = "Progress %"

    for cell in ws["5:5"]:
        cell.font = Font(name="Calibri", bold=True, color=white)
        cell.fill = PatternFill("solid", fgColor=teal)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    # Year row and month row
    year_row = 4
    month_row = 5
    first_month_col = 7  # G
    for i in range(total_months):
        month_num = ((start_month - 1 + i) % 12) + 1
        year_num = start_year + ((start_month - 1 + i) // 12)
        col = first_month_col + i
        ws.cell(row=month_row, column=col, value=date(year_num, month_num, 1).strftime("%b %Y"))
        ws.cell(row=month_row, column=col).font = Font(name="Calibri", bold=True, color=white, size=9)
        ws.cell(row=month_row, column=col).fill = PatternFill("solid", fgColor=teal)
        ws.cell(row=month_row, column=col).alignment = Alignment(horizontal="center", vertical="center", text_rotation=45)
        ws.cell(row=month_row, column=col).border = border

    year_blocks = [(2026, 3), (2027, 12), (2028, 12), (2029, 9)]
    col_start = first_month_col
    for year, span in year_blocks:
        col_end = col_start + span - 1
        ws.merge_cells(start_row=year_row, start_column=col_start, end_row=year_row, end_column=col_end)
        cell = ws.cell(row=year_row, column=col_start, value=str(year))
        cell.font = Font(name="Calibri", bold=True, color=navy)
        cell.fill = PatternFill("solid", fgColor=header_fill)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
        for c in range(col_start, col_end + 1):
            ws.cell(row=year_row, column=c).border = border
            ws.cell(row=year_row, column=c).fill = PatternFill("solid", fgColor=header_fill)
        col_start = col_end + 1

    tasks = [
        ("Programme Registration and Study Planning", (2026, 10), (2026, 10), 0),
        ("Preliminary Literature Review", (2026, 10), (2027, 1), 0),
        ("Research Problem Refinement", (2026, 11), (2027, 2), 0),
        ("Conceptual Framework and Proposal Writing", (2026, 12), (2027, 4), 0),
        ("Proposal Presentation / Defence", (2027, 5), (2027, 6), 0),
        ("Module and Instrument Design", (2027, 7), (2027, 10), 0),
        ("Expert Validation", (2027, 11), (2027, 12), 0),
        ("Pilot Study", (2028, 1), (2028, 3), 0),
        ("Instrument and Module Refinement", (2028, 4), (2028, 5), 0),
        ("Main Data Collection", (2028, 6), (2028, 11), 0),
        ("Data Cleaning and Coding", (2028, 9), (2028, 12), 0),
        ("Data Analysis", (2028, 12), (2029, 3), 0),
        ("Chapter 4 Writing", (2029, 1), (2029, 4), 0),
        ("Chapter 5 Writing", (2029, 3), (2029, 5), 0),
        ("Full Thesis Compilation", (2029, 6), (2029, 7), 0),
        ("Submission for Examination", (2029, 8), (2029, 8), 0),
        ("Viva Voce", (2029, 9), (2029, 9), 0),
        ("Final Correction and Final Submission", (2029, 9), (2029, 9), 0),
    ]

    start_row = 6
    for idx, (task, start, end, progress) in enumerate(tasks, start=1):
        row = start_row + idx - 1
        duration = month_span(start, end)

        ws.cell(row=row, column=1, value=idx)
        ws.cell(row=row, column=2, value=task)
        ws.cell(row=row, column=3, value=date(start[0], start[1], 1))
        ws.cell(row=row, column=4, value=date(end[0], end[1], 1))
        ws.cell(row=row, column=5, value=duration)
        ws.cell(row=row, column=6, value=progress)

        ws.cell(row=row, column=3).number_format = "mmm yyyy"
        ws.cell(row=row, column=4).number_format = "mmm yyyy"
        ws.cell(row=row, column=6).number_format = "0%"

        for col in range(1, 7):
            ws.cell(row=row, column=col).border = border
            ws.cell(row=row, column=col).alignment = Alignment(vertical="center", horizontal="center")
            if col == 2:
                ws.cell(row=row, column=col).alignment = Alignment(vertical="center", horizontal="left", wrap_text=True)

        start_idx = month_index(start_year, start_month, start[0], start[1])
        end_idx = month_index(start_year, start_month, end[0], end[1])
        for i in range(total_months):
            col = first_month_col + i
            cell = ws.cell(row=row, column=col)
            cell.border = border
            cell.fill = PatternFill("solid", fgColor=light_fill)
            if start_idx <= i <= end_idx:
                cell.fill = PatternFill("solid", fgColor=bar_fill)

        if idx % 2 == 0:
            for col in range(1, first_month_col + total_months):
                current = ws.cell(row=row, column=col)
                if col < first_month_col and col != 6:
                    current.fill = PatternFill("solid", fgColor="FBFCFD")

    # Progress data bars
    progress_range = f"F{start_row}:F{start_row + len(tasks) - 1}"
    ws.conditional_formatting.add(
        progress_range,
        DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color=gold, showValue=True),
    )

    # Summary panel
    summary_row = start_row + len(tasks) + 2
    ws[f"A{summary_row}"] = "Study Duration"
    ws[f"B{summary_row}"] = "36 Months"
    ws[f"A{summary_row+1}"] = "Start Date"
    ws[f"B{summary_row+1}"] = "October 2026"
    ws[f"A{summary_row+2}"] = "End Date"
    ws[f"B{summary_row+2}"] = "September 2029"
    for r in range(summary_row, summary_row + 3):
        ws[f"A{r}"].font = Font(bold=True, color=navy)
        ws[f"A{r}"].fill = PatternFill("solid", fgColor=header_fill)
        ws[f"A{r}"].border = border
        ws[f"B{r}"].border = border

    # Widths
    widths = {
        "A": 6,
        "B": 40,
        "C": 14,
        "D": 14,
        "E": 16,
        "F": 12,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for col in range(first_month_col, first_month_col + total_months):
        ws.column_dimensions[get_column_letter(col)].width = 5.8

    # Freeze panes and view
    ws.freeze_panes = "G6"
    ws.sheet_view.showGridLines = True

    # Page setup
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "$1:$5"

    wb.save(OUT_PATH)
    print(OUT_PATH)


if __name__ == "__main__":
    build_workbook()
