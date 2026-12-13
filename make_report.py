"""
make_report.py — Builds "Runbook_App_Guide.pdf": a detailed, easy-English
user guide for the Runbook / Change Implementation Plan Creator.

Run:  python make_report.py
Output: Runbook_App_Guide.pdf  (next to this file)
Requires: reportlab  (pip install reportlab)
All text is deliberately simple English: short sentences, common words.
"""

import os
from datetime import datetime

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (BaseDocTemplate, Frame, Image, PageBreak,
                                PageTemplate, Paragraph, Spacer, Table,
                                TableStyle)
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "Runbook_App_Guide.pdf")
MAIN_FOLDER = r"C:\Users\avise\runbook_builder"
TEMPLATE_FOLDER = os.path.join(BASE, "templates")
OUTPUT_FOLDER = os.path.join(BASE, "output")

BLUE = colors.HexColor("#2F5496")
LIGHT_BLUE = colors.HexColor("#D9E2F3")
LIGHT_GREEN = colors.HexColor("#E2EFDA")
LIGHT_YELLOW = colors.HexColor("#FFF2CC")
LIGHT_RED = colors.HexColor("#FCE4E4")
GREY = colors.HexColor("#595959")
DARK = colors.HexColor("#262626")

ss = getSampleStyleSheet()
S = {
    "body": ParagraphStyle("body2", parent=ss["BodyText"], fontName="Helvetica",
                           fontSize=11.5, leading=16.5, textColor=DARK,
                           spaceAfter=6),
    "body_small": ParagraphStyle("body_small", parent=ss["BodyText"],
                                 fontName="Helvetica", fontSize=10.5, leading=15,
                                 textColor=DARK, spaceAfter=5),
    "h1": ParagraphStyle("h1", parent=ss["Heading1"], fontName="Helvetica-Bold",
                         fontSize=17, leading=21, textColor=BLUE,
                         spaceBefore=10, spaceAfter=8),
    "h2": ParagraphStyle("h2", parent=ss["Heading2"], fontName="Helvetica-Bold",
                         fontSize=13.5, leading=17, textColor=DARK,
                         spaceBefore=10, spaceAfter=5),
    "h3": ParagraphStyle("h3", parent=ss["Heading3"], fontName="Helvetica-Bold",
                         fontSize=11.5, leading=15, textColor=BLUE,
                         spaceBefore=8, spaceAfter=4),
    "bullet": ParagraphStyle("bullet", parent=ss["BodyText"], fontName="Helvetica",
                             fontSize=11.5, leading=16, textColor=DARK,
                             leftIndent=14, spaceAfter=3),
    "cell": ParagraphStyle("cell", parent=ss["BodyText"], fontName="Helvetica",
                           fontSize=10.5, leading=14, textColor=DARK),
    "cell_b": ParagraphStyle("cell_b", parent=ss["BodyText"],
                             fontName="Helvetica-Bold", fontSize=10.5, leading=14,
                             textColor=DARK),
    "cell_h": ParagraphStyle("cell_h", parent=ss["BodyText"],
                             fontName="Helvetica-Bold", fontSize=10.5, leading=14,
                             textColor=colors.white),
    "mono": ParagraphStyle("mono", parent=ss["BodyText"], fontName="Courier",
                           fontSize=10, leading=14, textColor=DARK, spaceAfter=4),
    "caption": ParagraphStyle("caption", parent=ss["BodyText"],
                              fontName="Helvetica-Oblique", fontSize=10,
                              leading=13, textColor=GREY, alignment=TA_CENTER,
                              spaceAfter=8),
    "cover_title": ParagraphStyle("cover_title", parent=ss["Title"],
                                  fontName="Helvetica-Bold", fontSize=30,
                                  leading=36, textColor=BLUE, spaceAfter=10),
    "cover_sub": ParagraphStyle("cover_sub", parent=ss["BodyText"],
                                fontName="Helvetica", fontSize=15, leading=21,
                                textColor=DARK, alignment=TA_CENTER, spaceAfter=8),
    "toc": ParagraphStyle("toc", parent=ss["BodyText"], fontName="Helvetica",
                          fontSize=12, leading=19, textColor=DARK),
}


def P(text, style="body"):
    return Paragraph(text, S[style])


def H1(text):
    return Paragraph(text, S["h1"])


def H2(text):
    return Paragraph(text, S["h2"])


def B(text):
    return Paragraph(text, S["bullet"], bulletText="•")


def NUM(n, text):
    return Paragraph(f"<b>{n}.</b>&nbsp;&nbsp;{text}", S["bullet"])


def table(data, widths, header=True, zebra=True):
    """data: list of rows; each cell str -> Paragraph(cell) or Paragraph(cell_h)."""
    rows = []
    for ri, row in enumerate(data):
        out = []
        for cell in row:
            if isinstance(cell, Paragraph):
                out.append(cell)
            elif header and ri == 0:
                out.append(Paragraph(str(cell), S["cell_h"]))
            else:
                out.append(Paragraph(str(cell), S["cell"]))
        rows.append(out)
    t = Table(rows, colWidths=widths, repeatRows=1 if header else 0)
    style = [
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B4C6E7")),
    ]
    if header:
        style.append(("BACKGROUND", (0, 0), (-1, 0), BLUE))
    if zebra:
        for ri in range(1, len(data)):
            if ri % 2 == 0:
                style.append(("BACKGROUND", (0, ri), (-1, ri),
                              colors.HexColor("#F2F6FC")))
    t.setStyle(TableStyle(style))
    return t


def callout(title, text, bg=LIGHT_BLUE):
    inner = [Paragraph(f"<b>{title}</b>", S["cell_b"]),
             Paragraph(text, S["body_small"])]
    t = Table([[inner]], colWidths=[170 * mm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), bg),
        ("BOX", (0, 0), (-1, -1), 0.8, BLUE),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    return t


def footer(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica", 9)
    canvas.setFillColor(GREY)
    canvas.drawString(18 * mm, 12 * mm,
                      "Runbook Creator - Easy Guide  |  Local app, nothing goes to the internet")
    canvas.drawRightString(192 * mm, 12 * mm, f"Page {doc.page}")
    # thin line above footer
    canvas.setStrokeColor(LIGHT_BLUE)
    canvas.setLineWidth(1.2)
    canvas.line(18 * mm, 15 * mm, 192 * mm, 15 * mm)
    canvas.restoreState()


def cover_footer(canvas, doc):
    canvas.saveState()
    canvas.setFillColor(BLUE)
    canvas.rect(0, 0, A4[0], 16 * mm, stroke=0, fill=1)
    canvas.setFillColor(colors.white)
    canvas.setFont("Helvetica-Bold", 10)
    canvas.drawCentredString(A4[0] / 2, 7 * mm,
                             "100% local  -  no internet  -  no cloud  -  your files stay on your computer")
    canvas.restoreState()


def build():
    doc = BaseDocTemplate(OUT, pagesize=A4,
                          leftMargin=18 * mm, rightMargin=18 * mm,
                          topMargin=16 * mm, bottomMargin=18 * mm,
                          title="Runbook Creator - Easy Guide",
                          author="Runbook Creator team")
    frame_cover = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height)
    frame_norm = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height)
    doc.addPageTemplates([
        PageTemplate(id="cover", frames=[frame_cover], onPage=cover_footer),
        PageTemplate(id="normal", frames=[frame_norm], onPage=footer),
    ])

    story = []
    today = datetime.now().strftime("%d %B %Y")

    # ---------------------------------------------------------------- cover
    story.append(Spacer(1, 26 * mm))
    story.append(Paragraph("Runbook / Change<br/>Implementation Plan<br/>Creator", S["cover_title"]))
    story.append(Paragraph("Easy Guide for Everyone", S["cover_sub"]))
    story.append(Spacer(1, 4 * mm))
    story.append(Paragraph(
        "Type the change details once.<br/>"
        "The computer fills your Excel template for you.<br/>"
        "No typing again and again. No mistakes. Big time saved.", S["cover_sub"]))
    story.append(Spacer(1, 10 * mm))
    info = [
        [Paragraph("<b>App folder (where the app lives)</b>", S["cell_b"]),
         Paragraph(MAIN_FOLDER, S["mono"])],
        [Paragraph("<b>Your templates folder</b>", S["cell_b"]),
         Paragraph(TEMPLATE_FOLDER, S["mono"])],
        [Paragraph("<b>Finished files go to</b>", S["cell_b"]),
         Paragraph(OUTPUT_FOLDER, S["mono"])],
        [Paragraph("<b>Guide date</b>", S["cell_b"]), Paragraph(today, S["cell"])],
    ]
    t = Table(info, colWidths=[58 * mm, 112 * mm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT_BLUE),
        ("BOX", (0, 0), (-1, -1), 0.8, BLUE),
        ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.white),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t)
    story.append(Spacer(1, 10 * mm))
    story.append(callout("In simple words",
                         "You fill one small form on the screen. You pick your Excel "
                         "template from a list. The app puts your Change Number, "
                         "dates, names and emails into the template, writes the "
                         "activity rows, and calculates durations. You only check "
                         "the file and send it. That is all.", LIGHT_GREEN))
    story.append(Spacer(1, 6 * mm))
    story.append(P("This guide uses very simple English. Short lines. Small steps. "
                   "Pictures in words. If you can use Excel and email, you can "
                   "use this app.", "caption"))
    # switch to normal template after cover
    from reportlab.platypus import NextPageTemplate
    story.append(NextPageTemplate("normal"))
    story.append(PageBreak())

    # ------------------------------------------------------------- contents
    story.append(H1("Contents"))
    toc_items = [
        "1. What is this app?",
        "2. Where is everything? (folders and files)",
        "3. Before you start - what you need",
        "4. How to open the app (step by step)",
        "5. How to fill the form (field by field)",
        "6. Split activities - breaking big work into small steps",
        "7. Choose your template from the dropdown",
        "8. How the app fills your template (3 ways)",
        "9. After you click Generate - check and send",
        "10. How to change or modify the app",
        "11. Safety and security - why you can trust it",
        "12. How it saves your time (before and after)",
        "13. One full example, start to finish",
        "14. If something goes wrong - simple solutions",
        "15. Quick cheat sheet (keep near your computer)",
        "Appendix A: File map - what is what, what not to delete",
        "Appendix B: Word meanings (simple glossary)",
        "The 5 golden rules",
    ]
    for item in toc_items:
        story.append(Paragraph(item, S["toc"]))
    story.append(Spacer(1, 6 * mm))
    story.append(callout("Who should read this guide?",
                         "Everyone. New joiners, experienced engineers, managers, "
                         "and reviewers. You do not need to be a computer expert. "
                         "Sections 1 to 9 and 13 to 15 are enough for daily use. "
                         "Section 10 is for changes and settings.", LIGHT_YELLOW))
    story.append(PageBreak())

    # ------------------------------------------------------------------ 1
    story.append(H1("1. What is this app?"))
    story.append(P("Often, before a change on a server or application, teams prepare "
                   "an Excel file. This file is called a <b>runbook</b> or "
                   "<b>change implementation plan</b>. It says: what work will happen, "
                   "on which system, at what time, who will do the work, and who "
                   "will check it."))
    story.append(P("In the old way, a person opens the Excel template and types the "
                   "same details again and again for every change: Change Number, "
                   "title, dates, reviewer name, email, and many activity rows. "
                   "It takes a lot of time. Typing mistakes are common."))
    story.append(P("<b>This app stops that repeated work.</b> You type the details "
                   "one time in a simple form. You select your ready Excel template "
                   "from a dropdown list. The app fills the template for you, "
                   "writes all activity rows, and calculates durations in minutes, "
                   "hours and days."))
    story.append(table([
        ["Without the app", "With this app"],
        ["Open template. Type everything by hand.", "Fill one small form."],
        ["Copy dates again and again. Calculate durations yourself.", "Pick dates on a calendar. Durations calculate themselves."],
        ["Easy to make a typing mistake.", "App checks your entries before making the file."],
        ["Every file looks a little different.", "Every file has the same neat template style."],
        ["About 20 to 30 minutes for one plan*", "About 2 to 5 minutes for one plan*"],
    ], [85 * mm, 85 * mm]))
    story.append(P("* Times are examples only. Your real time depends on the size "
                   "of your change. Even so, most users save a lot of time from "
                   "the second plan itself.", "caption"))
    story.append(H2("What the app makes for you"))
    story.append(B("One Excel file (.xlsx) with your template sheets."))
    story.append(B("Your Change Number, title, dates, reviewer and implementor "
                   "details filled in the right places."))
    story.append(B("Split activities as rows, with start and end times."))
    story.append(B("Duration in <b>minutes, hours and days</b> — as live Excel "
                   "formulas, so if you change a date later in Excel, durations "
                   "update automatically."))
    story.append(Spacer(1, 2 * mm))
    story.append(callout("Remember",
                         "The app never changes your original template file. It "
                         "always makes a <b>new</b> file with your details. Your "
                         "clean master template stays safe for the next change.",
                         LIGHT_GREEN))

    # ------------------------------------------------------------------ 2
    story.append(H1("2. Where is everything? (folders and files)"))
    story.append(P("Everything lives in one main folder on this Windows computer. "
                   "Nothing is hidden. Nothing is on the internet."))
    story.append(Spacer(1, 2 * mm))
    story.append(P(f"<b>Main app folder:</b>", "body"))
    story.append(P(MAIN_FOLDER, "mono"))
    story.append(Spacer(1, 2 * mm))
    story.append(table([
        ["Folder / file", "What is it?"],
        [r"<b>run.bat</b>", "Double-click this to start the app. The front door."],
        [r"<b>runbook_gui.py</b>", "The screen you see and use (the form). Do not delete."],
        [r"<b>master_template.py</b>", "Makes Excel files from the built-in XML template. Do not delete."],
        [r"<b>excel_template.py</b>", "Fills your pre-existing Excel templates. Do not delete."],
        [r"<b>templates</b>  (folder)", "<b>Your template folder.</b> Put your .xlsx / .xlsm templates here. They appear in the dropdown."],
        [r"<b>templates\template.xml</b>", "Built-in master template definition (also shown in the dropdown)."],
        [r"<b>templates\Example_Preexisting_Template.xlsx</b>", "A free sample template to try and learn from. Safe to delete later."],
        [r"<b>output</b>  (folder)", "Finished Excel files are saved here by default. You can also choose any other folder when saving."],
        [r"<b>template.xml</b>  (main folder)", "Backup copy of the built-in template. Leave it there."],
        [r"<b>Runbook_App_Guide.pdf</b>", "This guide."],
        [r"<b>README.md</b>", "Short notes for computer helpers. Normal users do not need it."],
        [r"<b>make_report.py / make_example_template.py</b>", "Helper files that made this guide and the sample template. Normal users do not need them."],
        [r"<b>requirements.txt</b>", "List of small helper programs the app needs. Leave it there."],
    ], [62 * mm, 108 * mm]))
    story.append(Spacer(1, 3 * mm))
    story.append(P("Folder picture (in words):", "body"))
    tree = """runbook_builder\\
|-- run.bat ...................... double-click to start
|-- runbook_gui.py ............... the screen / form
|-- templates\\ ................... YOUR templates go here
|   |-- template.xml
|   `-- Example_Preexisting_Template.xlsx
|-- output\\ ...................... finished files land here
`-- Runbook_App_Guide.pdf ........ this guide"""
    for line in tree.splitlines():
        story.append(Paragraph(line.replace(" ", "&nbsp;"), S["mono"]))
    story.append(Spacer(1, 2 * mm))
    story.append(callout("One folder, easy to find",
                         "If you forget the path, open File Explorer, go to "
                         "C:\\Users, then your user folder, then runbook_builder. "
                         "You can also copy the whole folder to another place "
                         "(for example a safe shared folder) and run run.bat "
                         "from there. The app will still work.", LIGHT_YELLOW))

    # ------------------------------------------------------------------ 3
    story.append(H1("3. Before you start - what you need"))
    story.append(B("A Windows computer (this app is made for Windows)."))
    story.append(B("Python already installed on this machine — it is done, "
                   "you do not need to do anything."))
    story.append(B("Microsoft Excel (or a compatible program) to open and check "
                   "the finished file — only for checking, not for typing."))
    story.append(B("Your Excel templates in the templates folder (see Section 7). "
                   "If you have none yet, use the built-in template or the free "
                   "sample — the app works right away."))
    story.append(Spacer(1, 2 * mm))
    story.append(P("You do <b>not</b> need: internet, a login, a password, a cloud "
                   "account, or any payment. The app runs fully on this computer."))
    story.append(H2("If you move the app to a new computer"))
    story.append(NUM(1, "Copy the whole <b>runbook_builder</b> folder to the new computer."))
    story.append(NUM(2, f"Open Command Prompt in that folder and run: "
                        f"<b>pip install -r requirements.txt</b> (one time only, needs internet once)."))
    story.append(NUM(3, "Double-click <b>run.bat</b>. Done."))
    story.append(P("After this one-time setup, daily use needs no internet at all.", "body_small"))

    # ------------------------------------------------------------------ 4
    story.append(H1("4. How to open the app (step by step)"))
    story.append(NUM(1, f"Open File Explorer and go to: <b>{MAIN_FOLDER}</b>"))
    story.append(NUM(2, "Double-click <b>run.bat</b>."))
    story.append(NUM(3, "Wait 2 to 3 seconds. The app window will open. Its title "
                        "says: <i>Runbook / Change Implementation Plan Creator (local, offline)</i>."))
    story.append(NUM(4, "Start filling the form from the top."))
    story.append(Spacer(1, 2 * mm))
    story.append(callout("A black window may flash - that is normal",
                         "run.bat opens a small black window, then the app screen "
                         "opens. Leave the black window open while you work. "
                         "Close the app screen when you finish; the black window "
                         "will close by itself. If you close the black window "
                         "first, the app will also close.", LIGHT_YELLOW))
    story.append(H2("The app screen has 4 parts"))
    story.append(table([
        ["Part on screen", "What you do there"],
        ["1. Change Details", "Change Number, Title, overall dates, main activity and CI."],
        ["2. Reviewer & Implementor", "Names and email addresses of the two people."],
        ["3. Split Activities", "Small steps of the work, one row per step (optional but recommended)."],
        ["4. Choose Template & Generate", "Pick template from dropdown, then make the Excel file."],
    ], [58 * mm, 112 * mm]))

    # ------------------------------------------------------------------ 5
    story.append(H1("5. How to fill the form (field by field)"))
    story.append(P("Type in the white boxes. Fields with <b>*</b> are compulsory. "
                   "The app will stop you with a clear message if something is "
                   "missing or wrong — nothing bad can happen, just fix and continue."))
    story.append(table([
        ["Box on screen", "Type what? (example)"],
        ["Change No / Task Number *", "Your change ticket number. Example: CHG1234567"],
        ["Change Title *", "Short heading of the work. Example: Patch PROD servers"],
        ["Overall Start * / Overall End *", "Full change window start and end. Use the Pick button (calendar) or type like 20-12-2026 10:30"],
        ["Primary Activity Name", "Main first step. Example: Backup"],
        ["Primary CI Name", "System / server name. Example: APP-01"],
        ["Reviewer Name *", "Person who checks your work. Example: Priya Sharma"],
        ["Reviewer Contact (Email) *", "Reviewer's email. Example: priya@example.com"],
        ["Implementor Name *", "Person who does the work. Example: Alex John"],
        ["Implementor Contact (Email) *", "Implementor's email. Example: alex@example.com"],
    ], [58 * mm, 112 * mm]))
    story.append(H2("Dates: the simple rule"))
    story.append(P("Every date in this app is written as <b>dd-mm-yyyy hh:mm</b>. "
                   "In simple words: <b>day - month - year, then hour : minute</b>."))
    story.append(table([
        ["You see", "It means"],
        ["20-12-2026 10:30", "20th December 2026, at 10:30 in the morning"],
        ["21-12-2026 16:05", "21st December 2026, at 4:05 in the afternoon (16:05)"],
    ], [50 * mm, 120 * mm]))
    story.append(P("Easiest way: click the <b>Pick</b> button next to the date box. "
                   "A calendar opens. Click your date, set hour and minute, click "
                   "OK. The app writes the correct format for you. No mistakes."))
    story.append(callout("End date must be after start date",
                         "Example: Start 20-12-2026 10:00, End 20-12-2026 16:00 - "
                         "correct (6 hours). If you type End before Start, the app "
                         "will warn you. Just fix the boxes and try again.",
                         LIGHT_YELLOW))
    story.append(H2("Good habits (30 seconds that save rework)"))
    story.append(B("Copy-paste Change Number and emails from the ticket/mail — do not retype them from memory."))
    story.append(B("Write the Title short and clear, like a newspaper heading."))
    story.append(B("Double-check emails once before Generate (one wrong letter = mail goes to the wrong person)."))

    # ------------------------------------------------------------------ 6
    story.append(H1("6. Split activities - breaking big work into small steps"))
    story.append(P("Most changes are not one step. They are small steps one after "
                   "another. For example: first take a backup, then patch, then "
                   "check. These small steps are called <b>split activities</b>."))
    story.append(table([
        ["Step", "Activity", "CI", "Start", "End", "Duration"],
        ["1", "Backup", "APP-01", "20-12-2026 10:00", "20-12-2026 10:30", "30 min"],
        ["2", "Patch", "APP-02", "20-12-2026 10:30", "20-12-2026 13:00", "2.5 hours"],
        ["3", "Verify", "APP-01", "20-12-2026 13:00", "20-12-2026 16:00", "3 hours"],
    ], [12 * mm, 30 * mm, 20 * mm, 36 * mm, 36 * mm, 36 * mm]))
    story.append(H2("How to add steps"))
    story.append(NUM(1, "In part 3 (Split Activities), click <b>+ Add Split Activity</b>."))
    story.append(NUM(2, "Type Activity Name and CI Name."))
    story.append(NUM(3, "Click the calendar button for Start and End. Pick date and time. The duration shows below automatically — check it says what you expect."))
    story.append(NUM(4, "Click <b>Save Activity</b>. The row appears in the list."))
    story.append(NUM(5, "Repeat for every step."))
    story.append(H2("Useful buttons"))
    story.append(B("<b>Add From Form Above</b> — quickly adds the Primary Activity and dates from part 1 as the first row. Good for a fast start."))
    story.append(B("<b>Edit Selected</b> — change a row. You can also double-click a row."))
    story.append(B("<b>Delete Selected</b> — remove a wrong row."))
    story.append(callout("What if I add no steps?",
                         "No problem. The app will use the Primary Activity Name "
                         "and CI Name from part 1, with the overall start and end "
                         "dates, as the single row. Use split activities when your "
                         "work really has many steps and times.", LIGHT_GREEN))
    story.append(P("In the finished Excel file, every activity row gets duration "
                   "formulas: minutes = (End − Start) × 1440, hours = × 24, "
                   "days = End − Start. You never calculate by hand."))

    # ------------------------------------------------------------------ 7
    story.append(H1("7. Choose your template from the dropdown"))
    story.append(P("A <b>template</b> is your ready-made Excel file with your "
                   "company style: headings, colours, borders, your standard "
                   "sheets. You make it once. The app fills it for every change."))
    story.append(H2("Add your templates (one time)"))
    story.append(NUM(1, f"Copy your .xlsx (or .xlsm) template files into: <b>{TEMPLATE_FOLDER}</b>"))
    story.append(NUM(2, "In the app, part 4, click <b>Refresh</b>."))
    story.append(NUM(3, "Your files now appear in the dropdown list."))
    story.append(NUM(4, "Select one. The full file path shows below the dropdown — always check it once."))
    story.append(P("Only files in the templates folder appear automatically. "
                   "For a one-time file from another folder, use <b>Browse...</b> — "
                   "it will be added to the list for this session."))
    story.append(H2("Which template is selected first?"))
    story.append(B("If you have added your own Excel templates, the first one is selected for you."))
    story.append(B("Otherwise, the built-in XML template is selected."))
    story.append(B("The free sample (Example_Preexisting_Template.xlsx) is in the list so you can learn and try safely."))
    story.append(callout("Your original template is never changed",
                         "The app opens a copy in memory, fills it, and saves a "
                         "<b>new</b> file at the place <b>you</b> choose. You can "
                         "use the same master template for the next 100 changes. "
                         "That is the whole point of a template.", LIGHT_GREEN))
    story.append(H2("Two kinds of templates in the dropdown"))
    story.append(table([
        ["Kind", "Meaning"],
        ["Excel template (.xlsx / .xlsm)", "Your own pre-existing Excel file, filled automatically (Section 8)."],
        ["Built-in XML template", "The standard 3-sheet layout built into the app: Activities, Summary, Contacts &amp; Details."],
    ], [58 * mm, 112 * mm]))

    # ------------------------------------------------------------------ 8
    story.append(H1("8. How the app fills your template (3 ways)"))
    story.append(P("You do not need to change your template design. The app "
                   "understands three common styles. Your template can use any "
                   "one, or all three together."))
    story.append(H2("Way 1: Placeholders (special words in brackets)"))
    story.append(P("If your template cell contains words like "
                   "<b>{{change_number}}</b>, the app replaces that word with your "
                   "typed value. Supported words:"))
    story.append(table([
        ["Placeholder word", "Filled with"],
        ["{{change_number}}  (also {task_number})", "Change No / Task Number from the form"],
        ["{{title}}", "Change Title"],
        ["{{activity_name}} / {{ci_name}}", "Activity name / CI name of the step"],
        ["{{start_datetime}} / {{end_datetime}}", "Dates (overall, or the step's own dates on activity rows)"],
        ["{{reviewer_name}} / {{reviewer_email}}", "Reviewer name / email"],
        ["{{implementor_name}} / {{implementor_email}}", "Implementor name / email (implementer spelling also works)"],
    ], [72 * mm, 98 * mm]))
    story.append(P("Other bracket styles also work: <b>${...}</b>, "
                   "<b>&lt;&lt;...&gt;&gt;</b>, <b>[[...]]</b>, <b>%...%</b>, "
                   "and single { }. Capital or small letters do not matter. "
                   "A cell that contains <i>only</i> a date placeholder becomes a "
                   "real Excel date, correctly formatted."))
    story.append(H2("Way 2: Labelled cells (your normal template style)"))
    story.append(P("Most ready templates have labels like this:"))
    story.append(table([
        ["Label cell (your template)", "App fills the next cell with"],
        ["Change Number", "Your Change Number"],
        ["Reviewer Name / Reviewer Email", "Reviewer name / email from the form"],
        ["Implementor Name / Implementor Email", "Implementor name / email"],
        ["Overall Start Date / Start Date", "Overall start datetime"],
        ["Overall End Date / End Date", "Overall end datetime"],
        ["Change Title / Title", "Change Title"],
    ], [72 * mm, 98 * mm]))
    story.append(P("The value cell can be on the <b>right side</b> of the label "
                   "(most common) or <b>below</b> it. Dummy/example words already "
                   "in that cell are replaced. Cells that contain formulas in "
                   "your template are <b>never overwritten</b> — your calculations "
                   "stay safe."))
    story.append(H2("Way 3: Activity table (header row + rows)"))
    story.append(P("If your sheet has a header row like "
                   "<i>Activity Name | CI Name | Start | End | Duration (minutes)</i>, "
                   "the app writes one row per split activity below the header, "
                   "keeping your formatting. Duration columns get live Excel "
                   "formulas — or your own first-row formula is reused for every "
                   "new row. If your template has just one example row with "
                   "{{activity_name}} placeholders, the app expands it into as "
                   "many rows as you added steps."))
    story.append(callout("Best tip to prepare a template",
                         "Keep your labels clear (Change Number, Reviewer Name, "
                         "Start Date...) and keep one empty/value cell next to "
                         "each label. Or drop {{placeholders}} where values "
                         "should go. Either way, the app will find them. "
                         "You do not need to redesign your template.", LIGHT_YELLOW))

    # ------------------------------------------------------------------ 9
    story.append(H1("9. After you click Generate - check and send"))
    story.append(NUM(1, "Click <b>Generate Excel Runbook</b> (big button, bottom right)."))
    story.append(NUM(2, "A Save window opens. The app suggests a name like "
                        "<b>CHG1234567_Patch_PROD_servers.xlsx</b> in the output "
                        "folder. Change the folder or name if you wish, then Save."))
    story.append(NUM(3, "A confirmation message appears. It tells you how many "
                        "placeholders were replaced, labelled cells filled, and "
                        "activity rows written (for Excel templates). Read it once — "
                        "big numbers on a proper template are a good sign."))
    story.append(NUM(4, "Click <b>Yes</b> to open the folder, or No and open the file yourself."))
    story.append(H2("Always do this 30-second check"))
    story.append(B("Open the new file in Excel. Check Change Number, Title, dates."))
    story.append(B("Check reviewer and implementor names and emails."))
    story.append(B("Check activity rows and durations. If a date is wrong, fix the date in Excel — durations update themselves."))
    story.append(B("Check that no dummy words (like CHG-DUMMY or example.com) remain."))
    story.append(P("If everything looks right, send the file by your normal "
                   "process (mail, ticket attachment). The app's work is done."))
    story.append(callout("If a warning box appears instead",
                         "The app is protecting you. It lists exactly what to fix "
                         "(missing field, end before start, wrong email shape). "
                         "Fix the form and click Generate again. The app will "
                         "never make a half-broken file silently.", LIGHT_YELLOW))

    # ----------------------------------------------------------------- 10
    story.append(H1("10. How to change or modify the app"))
    story.append(P("There are easy changes (for everyone) and expert changes "
                   "(for a computer helper). Start with the easy ones."))
    story.append(H2("10.1 Easy changes - no code, for everyone"))
    story.append(B("<b>Add a new Excel template:</b> copy the .xlsx file into the templates folder, click Refresh in the app. Done."))
    story.append(B("<b>Change a template's look:</b> open your template in Excel, change colours/fonts/spacing, Save As <i>with a new file name</i> in the templates folder. Keep the old file as backup. Refresh the dropdown."))
    story.append(B("<b>Add placeholders to a template:</b> type {{change_number}} etc. where values should go (see Section 8). Save. Done."))
    story.append(B("<b>Change the built-in colours:</b> edit the <i>styles</i> part in templates\\template.xml (see 10.2), or simply use your own Excel template instead — most people do this."))
    story.append(Spacer(1, 2 * mm))
    story.append(callout("Golden rule before any change",
                        "Keep a backup copy of the file you will change. Example: "
                        "copy template.xml to template_old_backup.xml first. If "
                        "something looks wrong, copy the backup back. You can "
                        "never lose your work this way.", LIGHT_RED))
    story.append(H2("10.2 Changing the built-in XML template (trained person)"))
    story.append(P("File: <b>templates\\template.xml</b>. It is a text file — anyone "
                   "can open it in Notepad. In simple words, it has four parts:"))
    story.append(table([
        ["Part in template.xml", "Simple meaning"],
        ["form_fields", "List of form boxes and their names. For reference."],
        ["sheets / TabA, TabB, TabC", "What goes on each Excel sheet: headings, cells, formulas, column widths."],
        ["{row} in formulas", "Means 'this row'. The app replaces it with the real row number for every activity."],
        ["styles", "Colours, bold letters, borders. Names like header, label, value."],
    ], [52 * mm, 118 * mm]))
    story.append(P("Change carefully, save, reopen the app, and test with a dummy "
                   "change first. The generator is forgiving: if a sheet is "
                   "missing, it recreates a simple default — but always test "
                   "before using for real work."))
    story.append(H2("10.3 For a computer expert - the code files"))
    story.append(table([
        ["File", "Its job in simple words"],
        ["runbook_gui.py", "The window, form, calendar popups, dropdown, split-activity list."],
        ["master_template.py", "Builds the built-in 3-sheet file from template.xml. Date parsing, validation, Excel formulas."],
        ["excel_template.py", "Fills your pre-existing Excel templates: placeholders, label filling, activity tables."],
        ["make_example_template.py", "Re-creates the free sample template. Not needed for daily use."],
        ["make_report.py", "Re-creates this PDF guide. Not needed for daily use."],
    ], [58 * mm, 112 * mm]))
    story.append(P("Expert tips: keep the same file names and the same form field "
                   "names if you edit code, or the parts will not talk to each "
                   "other. After any code change, run: "
                   "<b>python -m py_compile runbook_gui.py master_template.py excel_template.py</b> "
                   "to check for typing errors, then test with a dummy change."))
    story.append(H2("10.4 Making a single .exe file (optional)"))
    story.append(P("If you want to give the app to a person without Python, a "
                   "computer expert can pack it into one .exe file with PyInstaller "
                   "(see README.md). Remember: the templates folder must travel "
                   "with the .exe. This step is optional — double-click run.bat "
                   "is enough for normal use on this computer."))

    # ----------------------------------------------------------------- 11
    story.append(H1("11. Safety and security - why you can trust it"))
    story.append(P("Many teams handle sensitive change details: server names, "
                   "dates, people's emails. This app was built keeping that in "
                   "mind. In simple words: <b>everything stays on this computer</b>."))
    story.append(H2("Why it is safe"))
    story.append(table([
        ["Safety point", "What it means for you"],
        ["No internet use", "The app never connects to the internet. It cannot send, upload or copy your data anywhere."],
        ["No cloud, no account", "No login, no password, no sign-up. Nothing leaves your machine."],
        ["No tracking", "The app does not watch you, remember extra copies, or phone home."],
        ["Your template stays untouched", "It fills a copy and saves a new file. Your master template cannot be damaged by generating."],
        ["You choose the save place", "Every file goes only where you clicked Save. Check the path in the Save window."],
        ["Checks before making", "Missing fields, wrong date order and bad emails are stopped with a clear warning."],
        ["Standard Excel output", "The result is a normal .xlsx file. You control where you send it afterwards."],
    ], [48 * mm, 122 * mm]))
    story.append(H2("Your part in staying safe (simple checklist)"))
    story.append(B("<b>Only use templates you trust.</b> A template is an Excel file from your own team — treat unknown files from strangers with care, as with any Excel file."))
    story.append(B("<b>.xlsm caution:</b> .xlsm files can contain macros (small programs). Only use .xlsm templates from your trusted team. If in doubt, use .xlsx templates instead."))
    story.append(B("<b>Keep backups</b> of your master templates before editing them (Section 10)."))
    story.append(B("<b>Share the output file, not the whole folder,</b> unless you mean to. The output folder contains finished plans."))
    story.append(B("<b>Lock your screen</b> as usual when you leave the computer. Keep normal office habits."))
    story.append(B("Keep Windows and Excel updated, as you already do for other work."))
    story.append(callout("Compare with the manual way",
                         "With manual Excel work, files often travel by email, "
                         "USB sticks and shared drives, with many copies floating "
                         "around. With this app, data is typed once, stays local, "
                         "and one clean output file is produced. Fewer copies, "
                         "fewer mistakes, easier control.", LIGHT_GREEN))

    # ----------------------------------------------------------------- 12
    story.append(H1("12. How it saves your time (before and after)"))
    story.append(P("The saving is not magic. It comes from removing repeated "
                   "typing and repeated checking. Here is a typical change, "
                   "step by step."))
    story.append(table([
        ["Step of the work", "Old manual way", "With this app"],
        ["Find and open the correct template", "Search folders and mail. Open, save a copy with a new name.", "Pick from dropdown. App opens its own copy."],
        ["Type Change Number, Title, dates", "Type everywhere the template needs it. Re-type if missed one place.", "Type once in the form. App fills every place."],
        ["Dates and durations", "Type each activity date. Calculate minutes/hours/days by hand or calculator. Mistakes common.", "Calendar picks. Durations are formulas. No calculation."],
        ["Reviewer & implementor details", "Type names/emails again on the contacts sheet and in notes.", "Type once. App fills sheet and placeholders everywhere."],
        ["Check the file", "Read the whole file slowly, hunting for blank or wrong cells.", "30-second check of the filled output (Section 9)."],
        ["Fix a date change", "Fix every cell that copied the old date, one by one.", "Fix one date in Excel — durations update automatically. Or fix the form and regenerate."],
    ], [42 * mm, 64 * mm, 64 * mm]))
    story.append(Spacer(1, 2 * mm))
    story.append(table([
        ["", "Typical manual time*", "Typical app time*"],
        ["One simple plan (1 activity)", "10-15 minutes", "2-3 minutes"],
        ["One plan with 3-5 activities", "20-30 minutes", "3-5 minutes"],
        ["Same person, many plans in a week", "Repeats full typing every time", "Form fill becomes faster; template choice is one click"],
    ], [62 * mm, 54 * mm, 54 * mm]))
    story.append(P("* Example times for understanding only. Your times will vary "
                   "with change size and typing speed.", "caption"))
    story.append(H2("Other savings, harder to count but real"))
    story.append(B("<b>Fewer mistakes:</b> calendars, checks, and one-time typing stop wrong dates and wrong emails."))
    story.append(B("<b>Same neat look every time:</b> every plan uses the approved template style. No messy one-off files."))
    story.append(B("<b>Easy for a new person:</b> a new joiner can produce a correct plan on day one by following Section 5."))
    story.append(B("<b>Easy to audit:</b> the output file name contains the Change Number, so files are easy to find later."))

    # ----------------------------------------------------------------- 13
    story.append(H1("13. One full example, start to finish"))
    story.append(P("Meet Ravi. He must prepare a plan for patching two servers. "
                   "Here is exactly what he does. Follow along — you can do the same."))
    steps13 = [
        ("Open the app", "Ravi double-clicks <b>run.bat</b> in "
         "C:\\Users\\avise\\runbook_builder. The form opens. Dates already show "
         "today +1 hour and +5 hours as a helpful start."),
        ("Fill Change Details", "Change Number: <b>CHG1234567</b>. Title: "
         "<b>Patch PROD servers</b>. He clicks Pick for Start: 20-12-2026, "
         "10:00. End: 20-12-2026, 16:00. Primary Activity: <b>Backup</b>. "
         "Primary CI: <b>APP-01</b>."),
        ("Fill people", "Reviewer: <b>Priya Sharma / priya@example.com</b>. "
         "Implementor: <b>Ravi Kumar / ravi@example.com</b> (himself)."),
        ("Add split activities", "He clicks <b>Add From Form Above</b> for the "
         "backup step, then <b>+ Add Split Activity</b> twice: "
         "<i>Patch / APP-02 / 10:30-13:00</i> and <i>Verify / APP-01 / 13:00-16:00</i>. "
         "Durations preview correctly: 30 min, 2.5 h, 3 h."),
        ("Choose template", "In the dropdown he selects his team's "
         "<b>Change_Plan_Template.xlsx</b> (copied earlier into the templates "
         "folder). The selected path shows below — correct."),
        ("Generate", "He clicks <b>Generate Excel Runbook</b>, keeps the "
         "suggested name <b>CHG1234567_Patch_PROD_servers.xlsx</b> in the output "
         "folder, and clicks Save."),
        ("Read confirmation", "Message: placeholders replaced, labelled cells "
         "filled, 3 activity rows written. Looks right."),
        ("30-second check", "He opens the file. Change Number right, dates "
         "right, three activity rows with durations 30 / 150 / 180 minutes, "
         "reviewer and implementor correct. No dummy text anywhere."),
        ("Send it", "Ravi attaches the file to the change ticket and mails "
         "Priya. Total time: about 4 minutes. His old manual way took about "
         "25 minutes and usually one correction round."),
    ]
    story.append(table(
        [["Step", "What Ravi did"]] +
        [[f"<b>{i+1}</b>", f"<b>{t}.</b><br/>{d}"] for i, (t, d) in enumerate(steps13)],
        [14 * mm, 156 * mm]))
    story.append(Spacer(1, 2 * mm))
    story.append(callout("Your turn",
                         "Try this example once with dummy data and the free "
                         "sample template. Practice is safe: make a file named "
                         "TEST, check it, delete it. After one practice run, "
                         "real work feels easy.", LIGHT_GREEN))

    # ----------------------------------------------------------------- 14
    story.append(H1("14. If something goes wrong - simple solutions"))
    story.append(table([
        ["Problem", "Simple solution"],
        ["App does not open / black window closes fast", "Double-click run.bat again. If it still fails, open Command Prompt in the app folder and run: python runbook_gui.py — the error message will show. Common cause: a helper program is missing (next row)."],
        ["Message: No module named 'openpyxl' (or tkcalendar)", "In the app folder run once: pip install -r requirements.txt  (needs internet this one time). Then start again."],
        ["My template is not in the dropdown", "Check: (1) file is inside the templates folder, (2) extension is .xlsx or .xlsm, (3) click Refresh, (4) file name does not start with ~$ (that is Excel's temporary lock file)."],
        ["Warning: a field is required / end before start", "Normal protection. Fill the marked fields; make End later than Start. Click Generate again."],
        ["Date box turns red / 'invalid date'", "Use the Pick calendar button, or type exactly dd-mm-yyyy hh:mm, e.g. 20-12-2026 10:30 (no slashes, no AM/PM text)."],
        ["App cannot save the file", "Close the same file if it is open in Excel (Excel locks open files). Choose a different folder/name in the Save window. Check you have permission in that folder."],
        ["Some cell in my template stayed empty", "The app fills labels and {{placeholders}}. Put a clear label or a {{placeholder}} in that cell (Section 8), save the template, Refresh, regenerate."],
        ["Durations show 0 in Excel", "Excel calculates on open. Press F9 to calculate now. Also check End is after Start."],
        ["Calendar picker shows typed dates only", "tkcalendar is missing on that machine. Run pip install -r requirements.txt for the popup calendar. Typed dates still work fully."],
        ["I picked the wrong template", "Nothing is lost. Your master template was never changed. Pick the correct template, generate again, delete the wrong output file."],
    ], [52 * mm, 118 * mm]))
    story.append(Spacer(1, 3 * mm))
    story.append(callout("A calm rule",
                         "The app cannot damage your master template and it will "
                         "warn you before making a doubtful file. If anything "
                         "looks strange, stop, read the message slowly, and fix "
                         "that one thing. Small fix, then try again.", LIGHT_YELLOW))

    # ----------------------------------------------------------------- 15
    story.append(H1("15. Quick cheat sheet (keep near your computer)"))
    story.append(callout("The whole job in 8 lines",
                         "1. Double-click <b>run.bat</b>.<br/>"
                         "2. Type Change Number, Title, and people details.<br/>"
                         "3. Pick Start/End dates with the calendar buttons.<br/>"
                         "4. Add split activities (or use Add From Form Above).<br/>"
                         "5. Pick your template in the dropdown (Refresh if just added).<br/>"
                         "6. Click <b>Generate Excel Runbook</b> and Save.<br/>"
                         "7. Open the file. Check dates, names, durations in 30 seconds.<br/>"
                         "8. Send the file. Done.", LIGHT_GREEN))
    story.append(Spacer(1, 3 * mm))
    story.append(table([
        ["Need", "Go to"],
        ["Start the app", f"{MAIN_FOLDER}\\run.bat"],
        ["Add / change my Excel templates", f"{TEMPLATE_FOLDER}  (then Refresh in app)"],
        ["Finished files (default)", OUTPUT_FOLDER],
        ["Built-in standard template", "Dropdown item: template.xml — built-in XML template"],
        ["Learn / practise safely", "Dropdown item: Example_Preexisting_Template.xlsx"],
        ["This guide again", f"{BASE}\\Runbook_App_Guide.pdf"],
    ], [62 * mm, 108 * mm]))
    story.append(Spacer(1, 3 * mm))
    story.append(P("<b>Safe?</b> Yes — local only, no internet, no cloud, your "
                   "master template is never changed. <b>Hard?</b> No — "
                   "if you can fill a form and click a calendar, you can do it."))

    # ------------------------------------------------------------- appendix A
    story.append(H1("Appendix A: File map - what is what, what not to delete"))
    story.append(table([
        ["Path", "Purpose", "Delete?"],
        [MAIN_FOLDER + r"\run.bat", "Start the app", "NO"],
        [MAIN_FOLDER + r"\runbook_gui.py", "App screen/form code", "NO"],
        [MAIN_FOLDER + r"\master_template.py", "Built-in XML Excel builder", "NO"],
        [MAIN_FOLDER + r"\excel_template.py", "Your Excel template filler", "NO"],
        [TEMPLATE_FOLDER + r"\template.xml", "Built-in template definition", "NO (backup first if editing)"],
        [TEMPLATE_FOLDER + r"\*.xlsx / *.xlsm", "YOUR templates", "Only your own old copies, if sure"],
        [OUTPUT_FOLDER + r"\*.xlsx", "Finished plans (your work)", "Yes, when no longer needed — your choice"],
        [MAIN_FOLDER + r"\Runbook_App_Guide.pdf", "This guide", "No need, but harmless to keep"],
        [MAIN_FOLDER + r"\README.md", "Short technical notes", "Harmless either way"],
        [MAIN_FOLDER + r"\requirements.txt", "Helper program list", "NO"],
    ], [68 * mm, 62 * mm, 40 * mm]))
    story.append(P("Files starting with ~$ in any folder are Excel's temporary "
                   "lock files while a file is open. Ignore them; Excel removes "
                   "them when it closes.", "body_small"))

    # ------------------------------------------------------------- appendix B
    story.append(H1("Appendix B: Word meanings (simple glossary)"))
    story.append(table([
        ["Word", "Simple meaning"],
        ["Runbook / Implementation Plan", "Excel file that explains the change work step by step."],
        ["Change", "Planned work on a system, with a ticket number for tracking."],
        ["Template", "A ready-made blank Excel file with company style. Fill it again and again."],
        ["CI", "Configuration Item — the server/application being changed. Example: APP-01."],
        ["Activity", "One small step of the work. Example: Backup."],
        ["Reviewer", "Senior person who checks the plan and work."],
        ["Implementor", "Person who actually does the work. (Implementer = same word, other spelling.)"],
        ["Placeholder", "A special word in a template, like {{title}}, replaced by the app with your value."],
        ["Formula", "Excel calculation in a cell, like =(D2-C2)*24. It updates itself when dates change."],
        ["Dropdown", "A list box where you click and choose one item."],
        ["Master template", "Your clean original template that is never changed — only copies are filled."],
    ], [52 * mm, 118 * mm]))
    story.append(Spacer(1, 4 * mm))
    story.append(H1("The 5 golden rules"))
    rules = [
        "<b>Keep master templates clean.</b> Generate copies; never type real data into the master.",
        "<b>Type once, check once.</b> Copy-paste numbers and emails; then a 30-second check of the output.",
        "<b>Backup before you change.</b> Copy the file first, then edit the copy.",
        "<b>Use your own templates from the templates folder.</b> Refresh the dropdown after adding a file.",
        "<b>Everything stays local.</b> No internet, no cloud — you decide where the finished file goes.",
    ]
    for i, r in enumerate(rules, 1):
        story.append(NUM(i, r))
    story.append(Spacer(1, 6 * mm))
    story.append(callout("You are ready",
                         "Open run.bat, fill the form, pick a template, and "
                         "generate your first plan today. After one practice "
                         "run, it becomes a 2-minute habit that saves many "
                         "hours over a year. Good luck, and happy changing!",
                         LIGHT_BLUE))

    doc.build(story)
    print("PDF written:", OUT)


if __name__ == "__main__":
    build()
