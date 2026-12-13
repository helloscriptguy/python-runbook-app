"""
master_template.py — Excel generator for Runbook / Change Implementation Plan.

Local-only, lightweight: reads the master XML template (in ./templates/template.xml,
falling back to ./template.xml) and writes a 3-sheet .xlsx workbook with openpyxl.
No network/cloud calls of any kind. All processing is on this machine.

Sheets
------
TabA (Activities) : one row per split activity. Columns
                    A Activity | B CI | C Start | D End | E Duration(min)
                    F Duration(hours) | G Duration(days)
                    E/F/G are live Excel formulas based on C/D of the same row.
TabB (Summary)    : change number/title + overall start/end. Overall durations
                    are Excel formulas referencing the start/end cells (B4/B5).
TabC (Contacts)   : reviewer + implementor name/email, plus change reference
                    (used for mail / task details).

Field mapping (form dict keys -> XML `field` attributes)
----------------------------------------------------------
change_number, title, activity_name, ci_name,
start_datetime, end_datetime (datetime objects),
reviewer_name, reviewer_email, implementor_name, implementor_email

Multiple activities: pass `activities=[{activity_name, ci_name,
start_datetime, end_datetime}, ...]`. If omitted/empty, a single row is
generated from the top-level form fields.
"""

import os
import re
import xml.etree.ElementTree as ET
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_CANDIDATES = [
    os.path.join(BASE_DIR, "templates", "template.xml"),  # master template folder
    os.path.join(BASE_DIR, "template.xml"),
]
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
DATE_FMT = "dd-mm-yyyy hh:mm"


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------
def find_template(path=None):
    """Return the first existing template path (explicit path wins)."""
    if path and os.path.isfile(path):
        return path
    for cand in TEMPLATE_CANDIDATES:
        if os.path.isfile(cand):
            return cand
    raise FileNotFoundError(
        "Master template not found. Looked in:\n" + "\n".join(TEMPLATE_CANDIDATES)
    )


def parse_dt(value):
    """Accept datetime or 'dd-mm-yyyy hh:mm' / 'dd-mm-yyyy hh:mm:ss' / ISO text."""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value
    s = str(value).strip()
    for fmt in ("%d-%m-%Y %H:%M", "%d-%m-%Y %H:%M:%S", "%Y-%m-%d %H:%M",
                "%Y-%m-%d %H:%M:%S", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    raise ValueError(f"Cannot parse datetime: {value!r} (expected dd-mm-yyyy hh:mm)")


def _col_letter(col0):
    return get_column_letter(int(col0) + 1)


def _cell_ref(row1, col0):
    return f"{_col_letter(col0)}{row1}"


def build_styles(root):
    """Convert <styles> in the XML into openpyxl style kwargs, keyed by name."""
    styles = {}
    styles_el = root.find("styles")
    if styles_el is None:
        return styles
    thin = Side(style="thin", color="BFBFBF")
    for st in styles_el.findall("style"):
        name = st.get("name")
        kw = {}
        f = st.find("font")
        if f is not None:
            kw["font"] = Font(
                bold=(f.get("bold") == "true"),
                color=f.get("color"),
                size=int(f.get("size", "11")),
            )
        fill = st.find("fill")
        if fill is not None and fill.get("fg_color"):
            kw["fill"] = PatternFill(
                patternType="solid", fgColor=fill.get("fg_color"),
                bgColor=fill.get("fg_color"),
            )
        al = st.find("alignment")
        if al is not None:
            kw["alignment"] = Alignment(
                horizontal=al.get("horizontal", "left"),
                vertical=al.get("vertical", "center"),
                wrap_text=(al.get("wrap_text") == "true"),
            )
        bd = st.find("border")
        if bd is not None:
            color = bd.get("color", "BFBFBF")
            side = Side(style=bd.get("style", "thin"), color=color)
            kw["border"] = Border(left=side, right=side, top=side, bottom=side)
            thin = side
        styles[name] = kw
    # fallbacks so a lean/customised template can never crash generation
    styles.setdefault("header", dict(
        font=Font(bold=True, color="FFFFFF", size=11),
        fill=PatternFill("solid", fgColor="2F5496", bgColor="2F5496"),
        alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
        border=Border(left=thin, right=thin, top=thin, bottom=thin)))
    styles.setdefault("label", dict(
        font=Font(bold=True, size=11),
        alignment=Alignment(horizontal="left", vertical="center"),
        border=Border(left=thin, right=thin, top=thin, bottom=thin)))
    styles.setdefault("value", dict(
        font=Font(size=11),
        alignment=Alignment(horizontal="left", vertical="center"),
        border=Border(left=thin, right=thin, top=thin, bottom=thin)))
    styles.setdefault("section_header", styles["header"])
    return styles


def _apply(cell, style_kw, number_format=None):
    if style_kw:
        if "font" in style_kw:
            cell.font = style_kw["font"]
        if "fill" in style_kw:
            cell.fill = style_kw["fill"]
        if "alignment" in style_kw:
            cell.alignment = style_kw["alignment"]
        if "border" in style_kw:
            cell.border = style_kw["border"]
    if number_format:
        cell.number_format = number_format


def _set_cell(ws, row1, col0, value, style_kw=None, number_format=None):
    cell = ws.cell(row=int(row1), column=int(col0) + 1, value=value)
    _apply(cell, style_kw, number_format)
    return cell


# ---------------------------------------------------------------------------
# sheet builders
# ---------------------------------------------------------------------------
def _build_activity_sheet(ws, sheet_el, form, activities, styles):
    # header row
    header_el = sheet_el.find("header")
    header_style = styles.get(header_el.get("style", "header"), styles["header"]) \
        if header_el is not None else styles["header"]
    header_row = int(header_el.get("row", "1")) if header_el is not None else 1
    if header_el is not None:
        for c in header_el.findall("cell"):
            _set_cell(ws, header_row, c.get("col", "0"), c.get("value", ""), header_style)

    data_el = sheet_el.find("data")
    start_row = int(data_el.get("start_row", str(header_row + 1))) if data_el is not None else 2

    # formula patterns from the template's first data row; sensible defaults if absent
    patterns = {4: "=(D{row}-C{row})*1440", 5: "=(D{row}-C{row})*24", 6: "=D{row}-C{row}"}
    formats = {4: "0.0", 5: "0.00", 6: "0.00"}
    field_by_col = {}
    if data_el is not None:
        first_row = data_el.find("row")
        if first_row is not None:
            for c in first_row.findall("cell"):
                col = int(c.get("col", "0"))
                if c.get("formula"):
                    patterns[col] = c.get("formula")
                if c.get("number_format"):
                    formats[col] = c.get("number_format")
                if c.get("field"):
                    field_by_col[col] = c.get("field")

    # rows to write: explicit activity list, else the single form activity
    acts = activities or [form]
    for i, act in enumerate(acts):
        r = start_row + i
        merged = dict(form)
        merged.update(act)
        _set_cell(ws, r, 0, merged.get(field_by_col.get(0, "activity_name"), ""), styles["value"])
        _set_cell(ws, r, 1, merged.get(field_by_col.get(1, "ci_name"), ""), styles["value"])
        _set_cell(ws, r, 2, parse_dt(merged.get(field_by_col.get(2, "start_datetime"))),
                  styles["value"], DATE_FMT)
        _set_cell(ws, r, 3, parse_dt(merged.get(field_by_col.get(3, "end_datetime"))),
                  styles["value"], DATE_FMT)
        for col in (4, 5, 6):
            formula = patterns[col].replace("{row}", str(r)) \
                                   .replace("$row", str(r))
            # tolerate templates using literal row tokens like {r}
            formula = formula.replace("{r}", str(r))
            _set_cell(ws, r, col, formula, styles["value"], formats[col])
    ws.freeze_panes = ws.cell(row=start_row, column=1).coordinate
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_setup.orientation = "landscape"


def _build_cells_sheet(ws, sheet_el, form, styles):
    cells_el = sheet_el.find("cells")
    if cells_el is None:
        return
    for c in cells_el.findall("cell"):
        row1 = int(c.get("row", "1"))
        col0 = int(c.get("col", "0"))
        style = styles.get(c.get("style", "value"), styles["value"])
        num_fmt = c.get("number_format")
        if c.get("formula"):
            value = c.get("formula")
        elif c.get("field"):
            raw = form.get(c.get("field"), "")
            value = parse_dt(raw) if c.get("field", "").endswith("datetime") else raw
            if num_fmt is None and value is not None and hasattr(value, "strftime"):
                num_fmt = DATE_FMT
        else:
            value = c.get("value", "")
        _set_cell(ws, row1, col0, value, style, num_fmt)
        merge = c.get("merge")
        if merge:
            try:
                ws.merge_cells(merge)
            except Exception:
                pass  # a bad merge in a custom template must not abort generation


def _apply_widths(ws, sheet_el):
    widths = sheet_el.find("column_widths")
    if widths is None:
        return
    for w in widths.findall("width"):
        letter = _col_letter(w.get("col", "0"))
        ws.column_dimensions[letter].width = float(w.get("value", "15"))


# ---------------------------------------------------------------------------
# public API
# ---------------------------------------------------------------------------
def suggest_filename(form):
    """Safe, descriptive output filename from change number + title."""
    raw = (str(form.get("change_number", "")).strip() + "_" +
           str(form.get("title", "")).strip())
    raw = re.sub(r'[\\/:*?"<>|]+', "-", raw).strip(" _-")
    raw = re.sub(r"\s+", "_", raw)[:80].strip("_")
    return (raw or "Runbook") + ".xlsx"


def _sanitised_form(form):
    f = dict(form)
    for k in ("start_datetime", "end_datetime"):
        if f.get(k) is not None:
            f[k] = parse_dt(f[k])
    return f


def validate_form(form, activities=None):
    """Return a list of human-readable problems (empty == OK). Raises nothing."""
    errors = []
    def need(key, label):
        if not str(form.get(key, "") or "").strip():
            errors.append(f"{label} is required.")
    need("change_number", "Change No / Task Number")
    need("title", "Change Title")
    need("reviewer_name", "Reviewer Name")
    need("reviewer_email", "Reviewer Email")
    need("implementor_name", "Implementor Name")
    need("implementor_email", "Implementor Email")
    for key, label in (("reviewer_email", "Reviewer Email"),
                       ("implementor_email", "Implementor Email")):
        v = str(form.get(key, "") or "").strip()
        if v and ("@" not in v or v.startswith("@") or v.endswith("@")):
            errors.append(f"{label} looks invalid: {v}")
    try:
        start, end = parse_dt(form.get("start_datetime")), parse_dt(form.get("end_datetime"))
        if start and end and end < start:
            errors.append("End DateTime is before Start DateTime.")
    except ValueError as e:
        errors.append(str(e))
    for i, act in enumerate(activities or []):
        try:
            s, e = parse_dt(act.get("start_datetime")), parse_dt(act.get("end_datetime"))
            if s and e and e < s:
                errors.append(f"Activity #{i+1} ({act.get('activity_name','')}) ends before it starts.")
        except ValueError as e:
            errors.append(f"Activity #{i+1}: {e}")
    return errors


def generate_workbook(form, activities=None, template_path=None, output_path=None):
    """
    Build the 3-sheet workbook and save it. Returns the saved path.

    form       : dict with the GUI field keys (see module docstring).
    activities : optional list of dicts for TabA split rows.
    output_path: optional; defaults to ./output/<change>_<title>.xlsx
    """
    template_file = find_template(template_path)
    root = ET.parse(template_file).getroot()
    styles = build_styles(root)
    form = _sanitised_form(form)
    acts = None
    if activities:
        acts = []
        for a in activities:
            a = dict(a)
            for k in ("start_datetime", "end_datetime"):
                if a.get(k) is not None:
                    a[k] = parse_dt(a[k])
            acts.append(a)

    wb = Workbook()
    sheets_el = root.find("sheets")
    sheet_els = sheets_el.findall("sheet") if sheets_el is not None else []
    created = set()
    for idx, sheet_el in enumerate(sheet_els):
        internal = sheet_el.get("name", f"Tab{chr(65+idx)}")
        display = sheet_el.get("display_name") or internal
        display = display[:31]  # Excel sheet-name limit
        if idx == 0:
            ws = wb.active
            ws.title = display
        else:
            ws = wb.create_sheet(display)
        created.add(internal)
        if internal == "TabA":
            _build_activity_sheet(ws, sheet_el, form, acts, styles)
        else:
            _build_cells_sheet(ws, sheet_el, form, styles)
        _apply_widths(ws, sheet_el)

    # Safety net: the 3 expected tabs must always exist, even if a custom
    # template was trimmed down (error-free execution requirement).
    for internal, display in (("TabA", "Activities"), ("TabB", "Summary"),
                              ("TabC", "Contacts & Details")):
        if internal not in created and display not in wb.sheetnames:
            ws = wb.create_sheet(display[:31])
            if internal == "TabA":
                _build_activity_sheet(ws, _fallback_sheet_el(), form, acts, styles)
            else:
                _build_cells_sheet(ws, _fallback_sheet_el(), form, styles)

    if not output_path:
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        output_path = os.path.join(OUTPUT_DIR, suggest_filename(form))
    else:
        parent = os.path.dirname(os.path.abspath(output_path))
        os.makedirs(parent, exist_ok=True)
    wb.save(output_path)
    return output_path


def _fallback_sheet_el():
    """Minimal sheet definition used only if a tab is missing from the template."""
    return ET.fromstring(
        '<sheet name="TabX"><header row="1" style="header">'
        '<cell col="0" value="Activity Name"/><cell col="1" value="CI Name"/>'
        '<cell col="2" value="Start (dd-mm-yyyy hh:mm)"/>'
        '<cell col="3" value="End (dd-mm-yyyy hh:mm)"/>'
        '<cell col="4" value="Duration (minutes)"/>'
        '<cell col="5" value="Duration (hours)"/>'
        '<cell col="6" value="Duration (days)"/></header>'
        '<data start_row="2"><row>'
        '<cell col="0" field="activity_name"/><cell col="1" field="ci_name"/>'
        '<cell col="2" field="start_datetime"/><cell col="3" field="end_datetime"/>'
        '<cell col="4" formula="=(D{row}-C{row})*1440"/>'
        '<cell col="5" formula="=(D{row}-C{row})*24"/>'
        '<cell col="6" formula="=D{row}-C{row}"/></row></data>'
        '<cells>'
        '<cell row="1" col="0" value="Change Number" style="label"/>'
        '<cell row="1" col="1" field="change_number" style="value"/>'
        '<cell row="2" col="0" value="Reviewer Name" style="label"/>'
        '<cell row="2" col="1" field="reviewer_name" style="value"/>'
        '<cell row="3" col="0" value="Reviewer Email" style="label"/>'
        '<cell row="3" col="1" field="reviewer_email" style="value"/>'
        '<cell row="4" col="0" value="Implementor Name" style="label"/>'
        '<cell row="4" col="1" field="implementor_name" style="value"/>'
        '<cell row="5" col="0" value="Implementor Email" style="label"/>'
        '<cell row="5" col="1" field="implementor_email" style="value"/>'
        '</cells></sheet>'
    )


if __name__ == "__main__":
    # Smoke test: `python master_template.py` writes a sample workbook.
    now = datetime.now().replace(second=0, microsecond=0)
    sample = {
        "change_number": "CHG0000001", "title": "Sample change",
        "activity_name": "Backup", "ci_name": "SERVER-01",
        "start_datetime": now, "end_datetime": now,
        "reviewer_name": "Reviewer", "reviewer_email": "reviewer@example.com",
        "implementor_name": "Implementor", "implementor_email": "impl@example.com",
    }
    from datetime import timedelta
    sample["end_datetime"] = now + timedelta(hours=4)
    path = generate_workbook(sample)
    print("Sample workbook written:", path)
