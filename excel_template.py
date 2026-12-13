"""
excel_template.py — Automate PRE-EXISTING Excel templates (.xlsx / .xlsm).

Your existing runbook templates keep their exact formatting, merges, sheet
names and print setup. This module loads a template workbook, fills it from
the GUI form, and saves a NEW file — the template itself is never modified.

Three fill strategies run automatically, in this order, on every sheet:

1. PLACEHOLDERS — tokens anywhere in cell text are replaced, e.g.
       {{change_number}}  {title}  ${start_datetime}  <<reviewer_email>>
   A cell containing ONLY a datetime placeholder gets a real Excel datetime
   (formatted dd-mm-yyyy hh:mm) instead of text.
   Supported keys (case/space-insensitive):
       change_number (task_number, change_no, ...)
       title (change_title, ...)
       activity_name, ci_name
       start_datetime (start_date, planned_start, ...),
       end_datetime   (end_date, planned_end, ...)
       reviewer_name, reviewer_email
       implementor_name / implementer_name, implementor_email / implementer_email

2. LABELLED CELLS — if a cell's text is a known label ("Change Number",
   "Reviewer Name", "Start Date", "Implementor Email", ...), the cell to its
   RIGHT (or, failing that, BELOW) is filled with the form value — replacing
   any dummy/example text already there. Formula cells are never overwritten.

3. ACTIVITY TABLE — if a sheet has a header row containing activity / CI /
   start / end columns (TabA-style tables in pre-existing templates), one row
   per split activity is written under the header, reusing the first data
   row's formatting. Duration columns get live Excel formulas
   (minutes: =(End-Start)*1440, hours: *24, days: =End-Start), or the
   template's own first-row formula translated to each new row when present.
   A template with a single placeholder/example activity row (no recognisable
   header) is similarly expanded for extra activities.

Everything is local/offline. Returns a stats dict for the GUI confirmation.
"""

import copy
import glob
import os
import re
import xml.etree.ElementTree as ET  # noqa: F401  (kept for parity/debug)
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter

import master_template as mt

DATE_FMT = mt.DATE_FMT  # dd-mm-yyyy hh:mm
EXCEL_EXTS = (".xlsx", ".xlsm")
TEMPLATES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates")


# ---------------------------------------------------------------------------
# field / alias maps
# ---------------------------------------------------------------------------
def _norm(token):
    return re.sub(r"[^a-z0-9]+", "_", str(token).strip().lower()).strip("_")


_ALIASES = {
    "change_number": ["change_number", "changeno", "change_no", "change_id",
                      "task_number", "task_no", "tasknumber", "cr_number",
                      "change_ref", "change_reference"],
    "title": ["title", "change_title", "changetitle", "task_title", "subject",
              "change_name", "task_name_title"],
    "activity_name": ["activity_name", "activityname", "activity", "task_name",
                      "task", "activity_title"],
    "ci_name": ["ci_name", "ciname", "ci", "configuration_item", "ci_id"],
    "start_datetime": ["start_datetime", "startdatetime", "start_date",
                       "startdate", "start_time", "planned_start",
                       "planned_start_date", "change_start", "window_start",
                       "overall_start", "overall_start_date", "start",
                       "implementation_start"],
    "end_datetime": ["end_datetime", "enddatetime", "end_date", "enddate",
                     "end_time", "planned_end", "planned_end_date",
                     "change_end", "window_end", "overall_end",
                     "overall_end_date", "end", "implementation_end"],
    "reviewer_name": ["reviewer_name", "reviewername", "reviewer"],
    "reviewer_email": ["reviewer_email", "revieweremail", "reviewer_mail",
                       "reviewer_contact", "reviewer_email_id",
                       "reviewer_e_mail"],
    "implementor_name": ["implementor_name", "implementorname", "implementor",
                         "implementer_name", "implementername", "implementer"],
    "implementor_email": ["implementor_email", "implementoremail",
                          "implementor_mail", "implementor_contact",
                          "implementor_email_id", "implementor_e_mail",
                          "implementer_email", "implementeremail",
                          "implementer_mail", "implementer_contact",
                          "implementer_email_id"],
}
TOKEN_TO_FIELD = {}
for _field, _names in _ALIASES.items():
    TOKEN_TO_FIELD[_norm(_field)] = _field
    for _n in _names:
        TOKEN_TO_FIELD[_norm(_n)] = _field

# label text (normalised, trailing ':'/'*' removed) -> form field
LABEL_TO_FIELD = {}
for _field, _names in _ALIASES.items():
    for _n in _names:
        LABEL_TO_FIELD[_n.replace("_", " ")] = _field
# extra human label spellings
LABEL_TO_FIELD.update({
    "change no.": "change_number", "task no.": "change_number",
    "change number/task number": "change_number",
    "complete start date": "start_datetime", "start date & time": "start_datetime",
    "start date and time": "start_datetime",
    "complete end date": "end_datetime", "end date & time": "end_datetime",
    "end date and time": "end_datetime",
    "reviewer contact": "reviewer_email", "reviewer contact mail": "reviewer_email",
    "reviewer mail": "reviewer_email", "reviewer e mail": "reviewer_email",
    "implementor contact": "implementor_email",
    "implementer contact": "implementor_email",
    "implementer mail": "implementer_email",
    "contact mail": "implementor_email",
})

# placeholder patterns: {{x}} {x} ${x} <<x>> [[x]] %x%
_PLACEHOLDER_RE = re.compile(
    r"\{\{\s*([A-Za-z][A-Za-z0-9_ \-]*?)\s*\}\}"      # {{ token }}
    r"|\$\{\s*([A-Za-z][A-Za-z0-9_ \-]*?)\s*\}"       # ${ token }
    r"|<<\s*([A-Za-z][A-Za-z0-9_ \-]*?)\s*>>"         # << token >>
    r"|\[\[\s*([A-Za-z][A-Za-z0-9_ \-]*?)\s*\]\]"     # [[ token ]]
    r"|(?<![A-Za-z0-9_])\{\s*([A-Za-z][A-Za-z0-9_ \-]*?)\s*\}"  # { token }
    r"|%([A-Za-z][A-Za-z0-9_ \-]*?)%"                 # %token%
)


def _token_field(token):
    return TOKEN_TO_FIELD.get(_norm(token))


def _find_tokens(text):
    """Yield (match, canonical_field) for known-field placeholders in text."""
    if not isinstance(text, str):
        return
    for m in _PLACEHOLDER_RE.finditer(text):
        token = next(g for g in m.groups() if g is not None)
        field = _token_field(token)
        if field:
            yield m, field


def _fmt_text_value(field, value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime(DATE_FMT)
    return str(value)


# ---------------------------------------------------------------------------
# template discovery (for the GUI dropdown)
# ---------------------------------------------------------------------------
def list_templates(templates_dir=None):
    """
    Return template entries found in the master templates folder:
    [{display, path, kind}]  kind in {"excel", "xml", "example"}.
    Excel = user pre-existing .xlsx/.xlsm, xml = built-in XML master template.
    """
    templates_dir = templates_dir or TEMPLATES_DIR
    entries, seen_paths = [], set()

    def _add(path, kind):
        ap = os.path.abspath(path)
        if ap in seen_paths or not os.path.isfile(ap):
            return
        seen_paths.add(ap)
        base = os.path.basename(ap)
        display = f"{base}  —  Excel template" if kind == "excel" else \
                  f"{base}  —  built-in XML template"
        if kind == "example":
            display = f"{base}  —  example Excel template (try me)"
        entries.append({"display": display, "path": ap, "kind": "excel" if kind == "example" else kind})

    # user's own pre-existing Excel templates first (dropdown priority)
    excel_files = []
    if os.path.isdir(templates_dir):
        for pat in ("*.xlsx", "*.xlsm", "*.XLSX", "*.XLSM"):
            excel_files += glob.glob(os.path.join(templates_dir, pat))
    for f in sorted(set(excel_files), key=lambda p: os.path.basename(p).lower()):
        base = os.path.basename(f)
        if base.startswith("~$"):  # Excel lock file
            continue
        _add(f, "example" if base.lower().startswith("example") else "excel")

    # built-in XML master template(s)
    xml_candidates = [os.path.join(templates_dir, "template.xml"),
                      os.path.join(os.path.dirname(os.path.abspath(__file__)), "template.xml")]
    for cand in xml_candidates:
        if os.path.isfile(cand):
            _add(cand, "xml")
            break
    # any other user XML templates in the folder
    if os.path.isdir(templates_dir):
        for f in sorted(glob.glob(os.path.join(templates_dir, "*.xml")),
                        key=lambda p: os.path.basename(p).lower()):
            _add(f, "xml")
    return entries


def default_template_path(entries):
    """Prefer the user's first real Excel template, else the XML master."""
    for e in entries:
        if e["kind"] == "excel" and not os.path.basename(e["path"]).lower().startswith("example"):
            return e["path"]
    for e in entries:
        if e["kind"] == "xml":
            return e["path"]
    return entries[0]["path"] if entries else None


# ---------------------------------------------------------------------------
# small helpers
# ---------------------------------------------------------------------------
def _is_formula(value):
    return isinstance(value, str) and value.startswith("=")


def _norm_label(text):
    if not isinstance(text, str):
        return ""
    t = text.strip().lower().rstrip(":*").strip()
    t = re.sub(r"\s+", " ", t)
    t = re.sub(r"[^a-z0-9 .&/_-]", "", t).strip()
    return t.rstrip(":*").strip()


def _merged_top_left(ws):
    """Set of (row, col) that are the writable top-left of a merged range."""
    tops = set()
    for rng in ws.merged_cells.ranges:
        tops.add((rng.min_row, rng.min_col))
    return tops


def _in_merge_not_top(ws, row, col):
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return (row, col) != (rng.min_row, rng.min_col)
    return False


def _copy_style(src, dst):
    if src is None or src is dst:
        return
    if src.has_style:
        dst.font = copy.copy(src.font)
        dst.fill = copy.copy(src.fill)
        dst.border = copy.copy(src.border)
        dst.alignment = copy.copy(src.alignment)
        dst.number_format = src.number_format
        dst.protection = copy.copy(src.protection)


def _field_value(field, form, primary_activity, activity_row_context=False):
    """Resolve a field for placeholder/label filling.

    Activity fields come from the primary (first) split activity when present;
    datetime fields use the overall change window unless `activity_row_context`
    (the placeholder sits on an activity/example row), in which case they use
    that activity's own start/end.
    """
    if field in ("activity_name", "ci_name") and primary_activity:
        v = primary_activity.get(field)
        if v not in (None, ""):
            return v
    if field in ("start_datetime", "end_datetime") and activity_row_context and primary_activity:
        v = primary_activity.get(field)
        if v is not None:
            return v
    return form.get(field)


# ---------------------------------------------------------------------------
# per-sheet processing
# ---------------------------------------------------------------------------
def _detect_activity_table(ws):
    """Find a header row with activity/ci/start/end columns. Returns dict or None."""
    wanted = {
        "activity_name": {"activity name", "activity", "task name", "task"},
        "ci_name": {"ci name", "ci", "configuration item"},
        "start_datetime": {"start", "start date", "start time", "start datetime",
                           "start (dd-mm-yyyy hh:mm)"},
        "end_datetime": {"end", "end date", "end time", "end datetime",
                         "end (dd-mm-yyyy hh:mm)"},
    }
    max_row = min(ws.max_row, 60)
    max_col = min(ws.max_column, 30)
    for r in range(1, max_row + 1):
        labels = {}
        for c in range(1, max_col + 1):
            lab = _norm_label(ws.cell(row=r, column=c).value)
            if not lab:
                continue
            for field, names in wanted.items():
                if lab in names and field not in labels:
                    labels[field] = c
            if "duration" in lab:
                labels.setdefault("duration_cols", {})[c] = lab
        core = {"activity_name", "start_datetime", "end_datetime"}
        if core.issubset(labels) and len(labels) >= 3:
            return {"header_row": r, "cols": labels,
                    "duration_cols": labels.pop("duration_cols", {})}
    return None


def _duration_formula(header_label, template_formula, template_coord, dest_coord,
                      start_col, end_col, row):
    """Template's own formula (translated) wins; else synthesize from header."""
    if _is_formula(template_formula):
        try:
            return Translator(template_formula, origin=template_coord) \
                .translate_formula(dest=dest_coord)
        except Exception:
            pass
    s = f"{get_column_letter(start_col)}{row}"
    e = f"{get_column_letter(end_col)}{row}"
    lab = header_label.lower()
    if "minute" in lab or "min" in lab:
        return f"=({e}-{s})*1440"
    if "hour" in lab:
        return f"=({e}-{s})*24"
    return f"={e}-{s}"  # days / generic duration


def _write_activity_table(ws, table, activities, styles_src_row):
    """Write activity rows under a detected header. Returns rows written."""
    header = table["header_row"]
    cols = table["cols"]
    start_col, end_col = cols["start_datetime"], cols["end_datetime"]
    first_data_row = header + 1
    written = 0
    for i, act in enumerate(activities):
        r = first_data_row + i
        for field in ("activity_name", "ci_name"):
            if field in cols:
                c = ws.cell(row=r, column=cols[field])
                src = ws.cell(row=styles_src_row, column=cols[field]) if styles_src_row else None
                if i > 0:
                    _copy_style(src, c)
                c.value = act.get(field, "")
        for field, col in (("start_datetime", start_col), ("end_datetime", end_col)):
            c = ws.cell(row=r, column=col)
            if i > 0:
                _copy_style(ws.cell(row=styles_src_row, column=col), c)
            v = act.get(field)
            c.value = mt.parse_dt(v) if v not in (None, "") else None
            c.number_format = DATE_FMT
        for col, lab in table.get("duration_cols", {}).items():
            src_cell = ws.cell(row=styles_src_row, column=col) if styles_src_row else None
            tpl_formula = src_cell.value if src_cell is not None else None
            tpl_coord = src_cell.coordinate if src_cell is not None else None
            c = ws.cell(row=r, column=col)
            if i > 0:
                _copy_style(src_cell, c)
            c.value = _duration_formula(lab, tpl_formula, tpl_coord, c.coordinate,
                                         start_col, end_col, r)
        written += 1
    return written


def _process_sheet(ws, form, activities, primary, stats):
    table = _detect_activity_table(ws)
    header_row = table["header_row"] if table else None
    mapped_cols = set(table["cols"].values()) | set(table.get("duration_cols", {})) if table else set()

    # -- 1) placeholders (skip activity-table header + mapped data columns) --
    snapshot = {(c.row, c.column): c.value for row in ws.iter_rows() for c in row
                if isinstance(c.value, str)}
    # original texts of rows carrying activity/CI placeholders (for expansion).
    # Context is per-ROW: if a row contains an activity/CI token, every
    # placeholder in that row (incl. its start/end datetimes) belongs to the
    # activity, not to the overall change window.
    _row_fields = {}
    for (r, c), text in snapshot.items():
        if header_row is not None and r == header_row:
            continue
        if table and r >= header_row + 1 and c in mapped_cols:
            continue
        _row_fields.setdefault(r, set()).update(
            f for _, f in _find_tokens(text))
    rows_with_activity_tokens = {r for r, fs in _row_fields.items()
                                 if fs & {"activity_name", "ci_name"}}
    activity_placeholder_rows = {}
    for (r, c), text in snapshot.items():
        if r in rows_with_activity_tokens and list(_find_tokens(text)):
            activity_placeholder_rows.setdefault(r, {})[c] = text

    def _substitute(text, activity_ctx, on_activity_row):
        exact_hits = list(_find_tokens(text))
        if len(exact_hits) == 1 and text.strip() == exact_hits[0][0].group(0).strip() \
                and exact_hits[0][1].endswith("datetime"):
            v = _field_value(exact_hits[0][1], form, activity_ctx, on_activity_row)
            return mt.parse_dt(v) if v not in (None, "") else None
        def _sub(m):
            f = _token_field(next(g for g in m.groups() if g is not None))
            if not f:
                return m.group(0)
            return _fmt_text_value(f, _field_value(f, form, activity_ctx, on_activity_row))
        return _PLACEHOLDER_RE.sub(_sub, text)

    for row in ws.iter_rows():
        for cell in row:
            if _is_formula(cell.value) or not isinstance(cell.value, str):
                continue
            if header_row is not None and cell.row == header_row:
                continue
            if table and cell.row >= header_row + 1 and cell.column in mapped_cols:
                continue  # written by the activity-table step below
            hits = list(_find_tokens(cell.value))
            if not hits:
                continue
            fields_here = {f for _, f in hits}
            on_activity_row = cell.row in rows_with_activity_tokens or \
                bool(fields_here & {"activity_name", "ci_name"}) or \
                (len(fields_here) >= 2 and "start_datetime" in fields_here)
            cell.value = _substitute(cell.value, primary, on_activity_row)
            if isinstance(cell.value, datetime):
                cell.number_format = DATE_FMT
            stats["placeholders"] += 1

    # -- 1b) expand an example activity placeholder row for extra activities --
    # Snapshot BEFORE substitution is used above; insert rows so any totals or
    # notes below the example row shift down instead of being overwritten.
    if not table and len(activities) > 1 and activity_placeholder_rows:
        for prow in sorted(activity_placeholder_rows, reverse=True):
            col_texts = activity_placeholder_rows[prow]
            # snapshot of the whole example row (original values)
            orig_row = {}
            for c in range(1, ws.max_column + 1):
                orig_row[c] = snapshot.get((prow, c), ws.cell(row=prow, column=c).value)
            for extra_idx, act in enumerate(activities[1:], start=1):
                insert_at = prow + extra_idx
                ws.insert_rows(insert_at)
                for col, orig_text in col_texts.items():
                    dst = ws.cell(row=insert_at, column=col)
                    _copy_style(ws.cell(row=prow, column=col), dst)
                    dst.value = _substitute(orig_text, act, True)
                    if isinstance(dst.value, datetime):
                        dst.number_format = DATE_FMT
                # copy the row's other cells (serial no., notes, formulas)
                for col, orig_val in orig_row.items():
                    if col in col_texts or orig_val in (None, ""):
                        continue
                    if isinstance(orig_val, str) and list(_find_tokens(orig_val)):
                        continue  # handled above
                    dst = ws.cell(row=insert_at, column=col)
                    _copy_style(ws.cell(row=prow, column=col), dst)
                    if _is_formula(orig_val):
                        try:
                            dst.value = Translator(
                                orig_val, origin=ws.cell(row=prow, column=col).coordinate
                            ).translate_formula(dest=dst.coordinate)
                        except Exception:
                            dst.value = orig_val
                    elif isinstance(orig_val, (int, float)) and not isinstance(orig_val, bool):
                        dst.value = orig_val + extra_idx
                    else:
                        dst.value = orig_val
                stats["activity_rows"] += 1

    # -- 2) activity table -----------------------------------------------------
    if table:
        src_row = header_row + 1 if ws.max_row >= header_row + 1 else None
        stats["activity_rows"] += _write_activity_table(ws, table, activities, src_row)

    # -- 3) labelled-cell filling ----------------------------------------------
    merged_tops = _merged_top_left(ws)
    # snapshot labels first (we mutate value cells while iterating)
    cells_snapshot = [(c.row, c.column, c.value) for row in ws.iter_rows() for c in row]
    known_label_coords = {(r, c) for r, c, v in cells_snapshot
                          if _norm_label(v) in LABEL_TO_FIELD}
    for (r, c, v) in cells_snapshot:
        if header_row is not None and r == header_row and table:
            continue  # table headers are not summary labels
        field = LABEL_TO_FIELD.get(_norm_label(v))
        if not field:
            continue
        if _in_merge_not_top(ws, r, c):
            continue
        # target: right neighbour preferred, then below — but a non-empty
        # neighbour (the dummy/example value in the template) beats an empty
        # one, so vertical label->value layouts are handled too.
        target = None
        _cands = []
        for _order, (tr, tc) in enumerate(((r, c + 1), (r + 1, c))):
            if (tr, tc) in known_label_coords:
                continue
            if _in_merge_not_top(ws, tr, tc):
                continue
            tc_cell = ws.cell(row=tr, column=tc)
            if _is_formula(tc_cell.value):
                continue
            _cands.append((tc_cell.value not in (None, ""), -_order, tc_cell))
        if _cands:
            target = max(_cands, key=lambda x: (x[0], x[1]))[2]
        if target is None:
            continue
        already = target.value
        value = _field_value(field, form, primary, activity_row_context=False)
        if field.endswith("datetime"):
            new_value = mt.parse_dt(value) if value not in (None, "") else None
            if new_value is None:
                continue
            target.value = new_value
            target.number_format = DATE_FMT
        else:
            if value in (None, ""):
                continue
            target.value = str(value)
        if already != target.value:
            stats["label_fills"] += 1


# ---------------------------------------------------------------------------
# public API
# ---------------------------------------------------------------------------
def apply_excel_template(template_path, form, activities=None, output_path=None):
    """
    Fill a pre-existing .xlsx/.xlsm template from the form. Returns
    (saved_path, stats). The template file itself is never modified.
    Raises ValueError for unsupported extensions / unreadable template.
    """
    ext = os.path.splitext(str(template_path))[1].lower()
    if ext not in EXCEL_EXTS:
        raise ValueError(f"Unsupported template type '{ext}'. Use .xlsx or .xlsm "
                         f"(or pick the XML template for the built-in layout).")
    if not os.path.isfile(template_path):
        raise FileNotFoundError(f"Excel template not found: {template_path}")

    form = mt._sanitised_form(form)
    acts = []
    for a in (activities or []):
        a = dict(a)
        for k in ("start_datetime", "end_datetime"):
            if a.get(k) not in (None, ""):
                a[k] = mt.parse_dt(a[k])
        acts.append(a)
    primary = acts[0] if acts else form
    effective_acts = acts if acts else [form]

    keep_vba = ext == ".xlsm"
    wb = load_workbook(template_path, keep_vba=keep_vba)
    stats = {"sheets": len(wb.sheetnames), "placeholders": 0,
             "label_fills": 0, "activity_rows": 0}

    for ws in wb.worksheets:
        _process_sheet(ws, form, effective_acts, primary, stats)
        # placeholders in sheet names, e.g. "{{change_number}} Plan"
        if "{" in ws.title:
            new_title = ws.title
            for m, f in list(_find_tokens(ws.title)):
                v = _fmt_text_value(f, _field_value(f, form, primary, False))
                new_title = new_title.replace(m.group(0), v)
            new_title = re.sub(r'[\\/*?:\[\]]', "-", new_title)[:31].strip() or ws.title
            if new_title != ws.title and new_title not in wb.sheetnames:
                ws.title = new_title

    if not output_path:
        output_path = os.path.join(mt.OUTPUT_DIR, mt.suggest_filename(form))
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    return output_path, stats


if __name__ == "__main__":
    entries = list_templates()
    print("Templates found in", TEMPLATES_DIR)
    for e in entries:
        print(" -", e["display"], "=>", e["path"])
    print("Default:", default_template_path(entries))
