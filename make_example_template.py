"""
make_example_template.py — creates templates/Example_Preexisting_Template.xlsx

A sample of a typical pre-existing runbook template, showing the three ways
the app auto-fills it from the form:
  1. Labelled cells   ("Change Number" -> filled cell to its right, ...)
  2. Placeholders     ({{title}} inside sentences, {{reviewer_email}}, ...)
  3. Activity table   (header row + dummy row -> replaced by your split activities)

Run once:  python make_example_template.py
The generated file is safe to edit/delete — your real templates just need to
be dropped into the templates folder and selected from the dropdown.
"""

import os
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "templates", "Example_Preexisting_Template.xlsx")

HDR_FILL = PatternFill("solid", fgColor="2F5496", bgColor="2F5496")
HDR_FONT = Font(bold=True, color="FFFFFF", size=11)
LBL_FONT = Font(bold=True, size=11)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
DATE_FMT = "dd-mm-yyyy hh:mm"
DUMMY_DT = datetime(2020, 1, 1, 9, 0)


def put(ws, row, col, value, font=None, fill=None, fmt=None, align=None):
    c = ws.cell(row=row, column=col, value=value)
    if font:
        c.font = font
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    c.border = BORDER
    if align:
        c.alignment = align
    return c


def main():
    wb = Workbook()

    # --- Sheet 1: labelled cells + placeholders in prose -------------------
    ws = wb.active
    ws.title = "Implementation Plan"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.merge_cells("A1:B1")
    put(ws, 1, 1, "Change Implementation Plan",
        font=Font(bold=True, color="FFFFFF", size=14), fill=HDR_FILL,
        align=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[1].height = 24

    put(ws, 2, 1, "Change Number", font=LBL_FONT)
    put(ws, 2, 2, "CHG-DUMMY-0000")                       # label-fill replaces this
    put(ws, 3, 1, "Change Title", font=LBL_FONT)
    put(ws, 3, 2, "{{title}}")                            # placeholder replaces this
    put(ws, 4, 1, "Overall Start Date", font=LBL_FONT)
    put(ws, 4, 2, DUMMY_DT, fmt=DATE_FMT)
    put(ws, 5, 1, "Overall End Date", font=LBL_FONT)
    put(ws, 5, 2, DUMMY_DT, fmt=DATE_FMT)

    put(ws, 7, 1, "Reviewer Name", font=LBL_FONT)
    put(ws, 7, 2, "Dummy Reviewer")
    put(ws, 8, 1, "Reviewer Email", font=LBL_FONT)
    put(ws, 8, 2, "dummy.reviewer@example.com")
    put(ws, 9, 1, "Implementor Name", font=LBL_FONT)
    put(ws, 9, 2, "Dummy Implementor")
    put(ws, 10, 1, "Implementor Email", font=LBL_FONT)
    put(ws, 10, 2, "dummy.implementor@example.com")

    ws.merge_cells("A12:B12")
    put(ws, 12, 1,
        "Note: Change {{change_number}} — {{title}} will be implemented by "
        "{{implementor_name}} ({{implementor_email}}) and reviewed by "
        "{{reviewer_name}} ({{reviewer_email}}).",
        align=Alignment(wrap_text=True, vertical="center"))
    ws.row_dimensions[12].height = 45
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 46

    # --- Sheet 2: activity table (header + one dummy row) ------------------
    ws2 = wb.create_sheet("Activities")
    headers = ["Activity Name", "CI Name", "Start", "End",
               "Duration (minutes)", "Duration (hours)", "Duration (days)"]
    for col, h in enumerate(headers, start=1):
        put(ws2, 1, col, h, font=HDR_FONT, fill=HDR_FILL,
            align=Alignment(horizontal="center", vertical="center", wrap_text=True))
    put(ws2, 2, 1, "Example Activity")
    put(ws2, 2, 2, "SRV-00")
    put(ws2, 2, 3, DUMMY_DT, fmt=DATE_FMT)
    put(ws2, 2, 4, DUMMY_DT, fmt=DATE_FMT)
    put(ws2, 2, 5, "=(D2-C2)*1440", fmt="0.0")
    put(ws2, 2, 6, "=(D2-C2)*24", fmt="0.00")
    put(ws2, 2, 7, "=D2-C2", fmt="0.00")
    for col, w in enumerate([24, 18, 20, 20, 19, 17, 15], start=1):
        from openpyxl.utils import get_column_letter
        ws2.column_dimensions[get_column_letter(col)].width = w
    ws2.freeze_panes = "A2"

    # --- Sheet 3: placeholder example row with non-standard headers --------
    ws3 = wb.create_sheet("Tasks_As_List")
    for col, h in enumerate(["S.No", "Work Item", "Server", "From", "To"], start=1):
        put(ws3, 1, col, h, font=HDR_FONT, fill=HDR_FILL,
            align=Alignment(horizontal="center", vertical="center"))
    put(ws3, 2, 1, 1)
    put(ws3, 2, 2, "{{activity_name}}")
    put(ws3, 2, 3, "{{ci_name}}")
    put(ws3, 2, 4, "{{start_datetime}}", fmt=DATE_FMT)
    put(ws3, 2, 5, "{{end_datetime}}", fmt=DATE_FMT)
    for col, w in enumerate([8, 30, 20, 20, 20], start=1):
        from openpyxl.utils import get_column_letter
        ws3.column_dimensions[get_column_letter(col)].width = w

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    wb.save(OUT)
    print("Example template written:", OUT)


if __name__ == "__main__":
    main()
