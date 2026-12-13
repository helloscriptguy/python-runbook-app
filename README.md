# Runbook / Change Implementation Plan Creator

A lightweight, **100% local** Windows desktop app (Python + Tkinter) that builds
Excel runbooks / change implementation plans — either from the built-in
XML master template, or from **your own pre-existing Excel templates**
selected from a dropdown and auto-filled from the form.
Nothing goes to the cloud — there are no network calls of any kind. Everything
runs on your machine, and the output is a standard `.xlsx` file.

## Quick start

```bat
cd C:\Users\avise\runbook_builder
pip install -r requirements.txt
run.bat
```

(or just double-click `run.bat`)

## Files

| File | Purpose |
|---|---|
| `runbook_gui.py` | The Tkinter GUI (calendar pickers, split-activity table) |
| `master_template.py` | Built-in XML-template generator — reads the XML template, writes the `.xlsx` |
| `excel_template.py` | Fills your **pre-existing** `.xlsx/.xlsm` templates (placeholders + labelled cells + activity tables) |
| `templates/*.xlsx` | **Drop your pre-existing runbook templates here** — they appear in the dropdown |
| `templates/Example_Preexisting_Template.xlsx` | Sample pre-existing template to try (regenerate with `make_example_template.py`) |
| `template.xml` | Master template definition (XML with styles, sheets, formulas) |
| `templates/template.xml` | **Your master template folder** — the app loads this one first. Keep your master templates here and edit/swap as needed |
| `output/` | Generated `.xlsx` files land here by default |
| `Runbook_App_Guide.pdf` | **Easy-English user guide (17 pages)** — how to use, modify, safety, time saving, locations. Rebuild with `make_report.py` |
| `make_report.py` | Rebuilds the PDF guide |
| `run.bat` | Double-click launcher |
| `requirements.txt` | `openpyxl`, `tkcalendar` |

## How to use

1. **Change Details** — Change No / Task Number, Change Title, Overall
   Start/End (use the 📅 **Pick** buttons for the calendar, or type
   `dd-mm-yyyy hh:mm`), plus the Primary Activity Name / CI Name.
2. **Reviewer & Implementor** — name + contact email for both people.
3. **Split Activities (TabA)** — click **+ Add Split Activity** to add split
   tasks with their own activity name, CI, and start/end (calendar pickers in
   the dialog). Double-click a row to edit, select + Delete to remove.
   *If you add no splits, the Primary Activity from section 1 is used as the
   single TabA row.*
4. **Choose Template & Generate** — pick a template from the **dropdown**:
   your pre-existing Excel templates (from the `templates` folder), the
   example template, or the built-in XML template. Use **Refresh** after
   adding new files to the folder, or **Browse…** for a one-off file anywhere.
   Click **Generate Excel Runbook**, choose where to save, done. You get a
   confirmation listing how many placeholders were replaced, labelled cells
   filled, and activity rows written.

## Using your pre-existing Excel templates (the dropdown)

Drop any `.xlsx` / `.xlsm` runbook templates into the **`templates`** folder,
click **Refresh**, and select one from the dropdown. The app opens a copy of
your template, fills it from the form, and saves a new file — your template
file itself is **never modified**, and all formatting, merges, sheet names
and print settings are preserved.

On every sheet it auto-fills, in this order:

1. **Placeholders** anywhere in cell text — `{{change_number}}`, `{title}`,
   `${start_datetime}`, `<<reviewer_email>>`, `[[ci_name]]`, `%title%`
   (case/spaces don't matter). A cell containing *only* a datetime placeholder
   becomes a real Excel datetime. Keys: `change_number` (or `task_number`),
   `title`, `activity_name`, `ci_name`, `start_datetime`, `end_datetime`,
   `reviewer_name`, `reviewer_email`, `implementor_name`/`implementer_name`,
   `implementor_email`/`implementer_email`.
2. **Labelled cells** — if a cell says e.g. `Change Number`, `Reviewer Name`,
   `Implementor Email`, `Overall Start Date`, the cell to its **right**
   (or below, for vertical layouts) is filled with the form value, replacing
   dummy/example text. Existing formulas in the template are never overwritten.
3. **Activity tables** — a header row with Activity / CI / Start / End columns
   gets one row per split activity (with Duration minutes/hours/days
   formulas, or your template's own first-row formula). A template with a
   single example row of `{{activity_name}}` placeholders is likewise expanded
   for extra activities.

Try it: select **`Example_Preexisting_Template.xlsx — example (try me)`** in
the dropdown, fill the form, and generate — it demonstrates all three methods.
Once you add your own real templates, the first one is pre-selected by default.

> Tip: to make a template maximally auto-fillable, either add `{{...}}`
> placeholders where values go, or keep your existing labels
> (Change Number / Reviewer Name / Start Date …) with a value cell next to
> them — both are picked up automatically, no template redesign needed.
> Note: `.xlsm` templates keep their VBA macros; `.xlsx` templates with
> charts/images are preserved by openpyxl except for some advanced objects.

## The 3 sheets in every file

| Sheet | Content |
|---|---|
| **Activities** (TabA) | One row per split activity: Activity · CI · Start · End · **Duration (minutes / hours / days)** — all three durations are live Excel formulas: `=(D-C)*1440`, `=(D-C)*24`, `=D-C` |
| **Summary** (TabB) | Change number & title, overall start/end dates, and total duration in days/hours/minutes as formulas referencing the start/end cells (`=B5-B4`, etc.) |
| **Contacts & Details** (TabC) | Reviewer name/email, Implementor name/email, and the change reference (number + title) for mail/task linkage |

Because durations are **formulas**, editing a date later in Excel recalculates
everything automatically. Dates are stored as real Excel datetimes formatted
`dd-mm-yyyy hh:mm`.

## Customising the built-in XML template

Edit `templates\template.xml` (keep a backup!). The app reads:

- `<form_fields>` — documentation of the form fields
- `<sheets>` — sheet names, header labels, cells (`field=`, `value=`, `formula=`,
  `merge=`, `number_format=`), column widths, and TabA's data-row formula
  patterns (`{row}` is replaced with the actual Excel row number)
- `<styles>` — fonts, fills, alignment, borders referenced by name

The generator is defensive: if a tab is missing from a trimmed-down template,
it is recreated with sensible defaults, so generation never hard-fails on a
custom template.

## Security notes

- Fully offline: no uploads, no telemetry, no external calls.
- Only writes the `.xlsx` you choose, to the folder you choose.
- Runs from a local folder; move it anywhere (e.g. a restricted share).

## Optional: single-file .exe (for distribution to other machines)

```bat
pip install pyinstaller
pyinstaller --onefile --windowed --name RunbookCreator runbook_gui.py
```

> Note: with `--onefile`, keep a `templates` folder next to the `.exe` with
> `template.xml` and any `.xlsx` templates inside — the app looks there first.

## Troubleshooting

- **`ModuleNotFoundError: openpyxl`** → `pip install -r requirements.txt`
- **Calendar button types dates instead** → `tkcalendar` not installed; the app
  still works with typed `dd-mm-yyyy hh:mm` input. Install with
  `pip install tkcalendar` for the popup calendar.
- **Validation warnings** → the app lists exactly what to fix (missing
  fields, end before start, malformed email) before generating anything.
