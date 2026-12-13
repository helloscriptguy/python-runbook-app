"""
runbook_gui.py — Lightweight, local-only Windows GUI (Tkinter) for creating
Excel Runbooks / Change Implementation Plans.

- 100% offline: nothing leaves this machine (no network, no cloud, no telemetry).
- Calendar date+time pickers, dd-mm-yyyy hh:mm format throughout.
- Uses the master XML template in ./templates/template.xml (see master_template.py).
- Output: one .xlsx with 3 sheets — Activities (TabA), Summary (TabB),
  Contacts & Details (TabC). Durations are Excel formulas, so the file
  stays correct even if dates are later edited in Excel.

Run:  python runbook_gui.py
Deps: tkinter (built-in), openpyxl, tkcalendar (optional, for the calendar popup)
"""

import os
import subprocess
import sys
from datetime import datetime, timedelta

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import master_template as mt
import excel_template as xlt

try:
    from tkcalendar import Calendar
    HAVE_TKCALENDAR = True
except Exception:  # pragma: no cover - calendar is optional
    HAVE_TKCALENDAR = False

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FMT = "%d-%m-%Y %H:%M"  # dd-mm-yyyy hh:mm


def fmt_dt(dt):
    return dt.strftime(FMT) if dt else ""


def parse_entry(text):
    text = (text or "").strip()
    if not text:
        return None
    return mt.parse_dt(text)


# ---------------------------------------------------------------------------
# Calendar date+time picker popup
# ---------------------------------------------------------------------------
class DateTimePicker(tk.Toplevel):
    """Calendar (if tkcalendar is present) + hour/minute spinners. Modal."""

    def __init__(self, parent, initial=None):
        super().__init__(parent)
        self.title("Select Date & Time")
        self.resizable(False, False)
        self.transient(parent)
        self.result = None
        initial = initial or (datetime.now().replace(second=0, microsecond=0)
                              + timedelta(hours=1))
        self._build(initial)
        self.grab_set()
        self.wait_window(self)

    def _build(self, initial):
        body = ttk.Frame(self, padding=12)
        body.pack(fill="both", expand=True)
        if HAVE_TKCALENDAR:
            self.cal = Calendar(body, selectmode="day", date_pattern="dd-mm-yyyy",
                                firstweekday="monday", showweeknumbers=False)
            self.cal.set_date(initial.date())
            self.cal.pack(fill="x")
        else:
            ttk.Label(body, text="Date (dd-mm-yyyy):").pack(anchor="w")
            self.date_var = tk.StringVar(value=initial.strftime("%d-%m-%Y"))
            ttk.Entry(body, textvariable=self.date_var, width=14).pack(anchor="w", pady=(2, 8))
            self.cal = None

        trow = ttk.Frame(body)
        trow.pack(anchor="w", pady=(10, 2))
        ttk.Label(trow, text="Time:").pack(side="left")
        self.hour_var = tk.IntVar(value=initial.hour)
        self.min_var = tk.IntVar(value=initial.minute)
        ttk.Spinbox(trow, from_=0, to=23, width=3, textvariable=self.hour_var,
                    format="%02.0f").pack(side="left", padx=(6, 2))
        ttk.Label(trow, text=":").pack(side="left")
        ttk.Spinbox(trow, from_=0, to=59, increment=5, width=3,
                    textvariable=self.min_var, format="%02.0f").pack(side="left", padx=2)
        ttk.Label(trow, text="(hh : mm)").pack(side="left")
        self.preview = ttk.Label(body, foreground="#2F5496")
        self.preview.pack(anchor="w", pady=(4, 10))
        (self.hour_var.trace_add("w", lambda *_: self._refresh()),
         self.min_var.trace_add("w", lambda *_: self._refresh()))
        if self.cal is not None:
            self.cal.bind("<<CalendarSelected>>", lambda *_: self._refresh())
        self._refresh()

        brow = ttk.Frame(body)
        brow.pack(anchor="e")
        ttk.Button(brow, text="Cancel", command=self.destroy).pack(side="left", padx=4)
        ttk.Button(brow, text="OK", command=self._ok).pack(side="left")

    def _current(self):
        try:
            if self.cal is not None:
                d = self.cal.get_date()
            else:
                d = datetime.strptime(self.date_var.get().strip(), "%d-%m-%Y").date()
            return datetime(d.year, d.month, d.day,
                            int(self.hour_var.get()), int(self.min_var.get()))
        except Exception:
            return None

    def _refresh(self):
        cur = self._current()
        self.preview.config(text=fmt_dt(cur) if cur else "Enter a valid date/time")

    def _ok(self):
        cur = self._current()
        if cur is None:
            messagebox.showwarning("Invalid date", "Please pick a valid date and time.",
                                   parent=self)
            return
        self.result = cur
        self.destroy()


def pick_datetime(parent, current_text):
    """Open the picker; return chosen datetime or None if cancelled."""
    try:
        initial = parse_entry(current_text)
    except ValueError:
        initial = None
    return DateTimePicker(parent, initial).result


# ---------------------------------------------------------------------------
# Split-activity editor dialog
# ---------------------------------------------------------------------------
class ActivityDialog(tk.Toplevel):
    def __init__(self, parent, activity=None):
        super().__init__(parent)
        self.title("Split Activity" if activity else "Add Split Activity")
        self.resizable(False, False)
        self.transient(parent)
        self.result = None
        act = activity or {}
        self.vars = {
            "activity_name": tk.StringVar(value=act.get("activity_name", "")),
            "ci_name": tk.StringVar(value=act.get("ci_name", "")),
            "start_datetime": tk.StringVar(value=fmt_dt(act.get("start_datetime"))),
            "end_datetime": tk.StringVar(value=fmt_dt(act.get("end_datetime"))),
        }
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        self._row(body, 0, "Activity Name", "activity_name")
        self._row(body, 1, "CI Name", "ci_name")
        self._row(body, 2, "Start (dd-mm-yyyy hh:mm)", "start_datetime", calendar=True)
        self._row(body, 3, "End (dd-mm-yyyy hh:mm)", "end_datetime", calendar=True)
        self.dur = ttk.Label(body, foreground="#2F5496")
        self.dur.grid(row=4, column=0, columnspan=3, sticky="e", pady=(6, 10))
        for v in self.vars.values():
            v.trace_add("w", lambda *_: self._refresh_dur())
        brow = ttk.Frame(body)
        brow.grid(row=5, column=0, columnspan=3, sticky="e")
        ttk.Button(brow, text="Cancel", command=self.destroy).pack(side="left", padx=4)
        ttk.Button(brow, text="Save Activity", command=self._save).pack(side="left")
        self._refresh_dur()
        self.grab_set()
        self.wait_window(self)

    def _row(self, parent, r, label, key, calendar=False):
        ttk.Label(parent, text=label).grid(row=r, column=0, sticky="e", padx=(0, 8), pady=4)
        ttk.Entry(parent, textvariable=self.vars[key], width=24).grid(row=r, column=1, pady=4)
        if calendar:
            ttk.Button(parent, text="📅", width=4,
                       command=lambda k=key: self._pick(k)).grid(row=r, column=2, padx=4)

    def _pick(self, key):
        chosen = pick_datetime(self, self.vars[key].get())
        if chosen:
            self.vars[key].set(fmt_dt(chosen))

    def _refresh_dur(self):
        try:
            s, e = parse_entry(self.vars["start_datetime"].get()), \
                   parse_entry(self.vars["end_datetime"].get())
            if s and e:
                mins = (e - s).total_seconds() / 60
                self.dur.config(text=f"Duration: {mins:.0f} min  ({mins/60:.2f} h, {mins/1440:.2f} d)")
                return
        except ValueError:
            pass
        self.dur.config(text="Duration: —")

    def _save(self):
        try:
            start = parse_entry(self.vars["start_datetime"].get())
            end = parse_entry(self.vars["end_datetime"].get())
        except ValueError as exc:
            messagebox.showwarning("Invalid date/time", str(exc), parent=self)
            return
        if not self.vars["activity_name"].get().strip():
            messagebox.showwarning("Missing", "Activity Name is required.", parent=self)
            return
        if start and end and end < start:
            messagebox.showwarning("Invalid range", "End is before Start.", parent=self)
            return
        self.result = {
            "activity_name": self.vars["activity_name"].get().strip(),
            "ci_name": self.vars["ci_name"].get().strip(),
            "start_datetime": start, "end_datetime": end,
        }
        self.destroy()


# ---------------------------------------------------------------------------
# Main window
# ---------------------------------------------------------------------------
class RunbookApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Runbook / Change Implementation Plan Creator  (local, offline)")
        self.geometry("980x820")
        self.minsize(860, 700)
        self._vars = {}
        self.activities = []          # split activities for TabA
        self._template_entries = []   # [{display, path, kind}] for the dropdown
        self._template_by_display = {}
        self._custom_template_paths = []  # files added via Browse...
        self.template_choice_var = tk.StringVar()   # dropdown selection (display)
        self.template_path_var = tk.StringVar()     # full path of the selection
        self._build_ui()
        self._populate_template_dropdown()
        self._set_default_dates()

    @staticmethod
    def _default_template():
        try:
            return mt.find_template()
        except FileNotFoundError:
            return ""

    # -- layout ------------------------------------------------------------
    def _build_ui(self):
        try:
            ttk.Style(self).theme_use("clam")
        except tk.TclError:
            pass
        outer = ttk.Frame(self, padding=12)
        outer.pack(fill="both", expand=True)
        outer.columnconfigure(0, weight=1)

        # 1 — Change details
        chg = ttk.LabelFrame(outer, text="1 · Change Details", padding=10)
        chg.pack(fill="x", pady=(0, 10))
        chg.columnconfigure(1, weight=1)
        chg.columnconfigure(3, weight=1)
        self._entry(chg, 0, 0, "Change No / Task Number *", "change_number")
        self._entry(chg, 0, 2, "Change Title *", "title")
        self._datetime_row(chg, 1, "Overall Start *", "start_datetime")
        self._datetime_row(chg, 1, "Overall End *", "end_datetime", col=2)
        self._entry(chg, 2, 0, "Primary Activity Name", "activity_name")
        self._entry(chg, 2, 2, "Primary CI Name", "ci_name")

        # 2 — People
        people = ttk.LabelFrame(outer, text="2 · Reviewer & Implementor (TabC — mail / task details)", padding=10)
        people.pack(fill="x", pady=(0, 10))
        people.columnconfigure(1, weight=1)
        people.columnconfigure(3, weight=1)
        self._entry(people, 0, 0, "Reviewer Name *", "reviewer_name")
        self._entry(people, 0, 2, "Reviewer Contact (Email) *", "reviewer_email")
        self._entry(people, 1, 0, "Implementor Name *", "implementor_name")
        self._entry(people, 1, 2, "Implementor Contact (Email) *", "implementor_email")

        # 3 — Split activities (TabA)
        act_frame = ttk.LabelFrame(
            outer, text="3 · Split Activities — TabA  (if empty, the Primary Activity above is used)",
            padding=10)
        act_frame.pack(fill="both", expand=True, pady=(0, 10))
        cols = ("activity", "ci", "start", "end", "duration")
        self.tree = ttk.Treeview(act_frame, columns=cols, show="headings", height=6)
        for col, (title, width) in enumerate([
                ("Activity Name", 220), ("CI Name", 160),
                ("Start (dd-mm-yyyy hh:mm)", 170), ("End (dd-mm-yyyy hh:mm)", 170),
                ("Duration", 200)]):
            self.tree.heading(col, text=title)
            self.tree.column(col, width=width, anchor="w" if col < 2 else "center")
        scroll = ttk.Scrollbar(act_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", lambda _e: self._edit_activity())

        btns = ttk.Frame(act_frame)
        btns.pack(fill="x", pady=(8, 0))
        ttk.Button(btns, text="+ Add Split Activity", command=self._add_activity).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Edit Selected", command=self._edit_activity).pack(side="left", padx=6)
        ttk.Button(btns, text="Delete Selected", command=self._delete_activity).pack(side="left", padx=6)
        ttk.Button(btns, text="Add From Form Above", command=self._add_from_form).pack(side="left", padx=6)

        # 4 — Template dropdown + actions
        foot = ttk.LabelFrame(outer, text="4 · Choose Template & Generate", padding=10)
        foot.pack(fill="x", pady=(0, 10))
        foot.columnconfigure(1, weight=1)
        ttk.Label(foot, text="Template:").grid(row=0, column=0, sticky="e", padx=(0, 8), pady=3)
        self.template_combo = ttk.Combobox(
            foot, textvariable=self.template_choice_var, state="readonly")
        self.template_combo.grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=3)
        self.template_combo.bind("<<ComboboxSelected>>", self._on_template_selected)
        ttk.Button(foot, text="Refresh", command=self._refresh_templates)\
            .grid(row=0, column=2, padx=(0, 6), pady=3)
        ttk.Button(foot, text="Browse…", command=self._browse_template)\
            .grid(row=0, column=3, pady=3)
        ttk.Label(foot, text="Selected file:").grid(row=1, column=0, sticky="e", padx=(0, 8), pady=3)
        ttk.Entry(foot, textvariable=self.template_path_var, state="readonly")\
            .grid(row=1, column=1, columnspan=3, sticky="ew", pady=3)
        ttk.Label(foot, wraplength=900, foreground="#555555",
                  text="Drop your pre-existing .xlsx / .xlsm templates into the "
                       "templates folder, then Refresh. Placeholders like "
                       "{{change_number}} and labelled cells (Change Number, "
                       "Reviewer Name, Start Date…) are auto-filled from this "
                       "form — your template formatting is preserved. The "
                       "built-in XML template is also listed here.")\
            .grid(row=2, column=0, columnspan=4, sticky="w", pady=(4, 0))

        actions = ttk.Frame(outer)
        actions.pack(fill="x")
        ttk.Button(actions, text="Clear Form", command=self._clear).pack(side="left")
        ttk.Button(actions, text="Generate Excel Runbook", command=self._generate) \
            .pack(side="right", ipadx=8, ipady=4)
        self.status = ttk.Label(outer, text="", foreground="#555555", anchor="w")
        self.status.pack(fill="x", pady=(8, 0))
        if not HAVE_TKCALENDAR:
            self.status.config(text="Note: tkcalendar not installed — calendar picker uses "
                                    "typed dd-mm-yyyy dates. (pip install tkcalendar)")

    def _var(self, key):
        if key not in self._vars:
            self._vars[key] = tk.StringVar()
        return self._vars[key]

    def _entry(self, parent, row, col, label, key, span=1):
        c = col
        ttk.Label(parent, text=label).grid(row=row, column=c, sticky="e", padx=(0, 8), pady=5)
        ent_col = c + 1
        ttk.Entry(parent, textvariable=self._var(key)).grid(
            row=row, column=ent_col, columnspan=span, sticky="ew", pady=5)

    def _datetime_row(self, parent, row, label, key, col=0):
        ttk.Label(parent, text=label).grid(row=row, column=col, sticky="e", padx=(0, 8), pady=5)
        ttk.Entry(parent, textvariable=self._var(key), width=18).grid(
            row=row, column=col + 1, sticky="w", pady=5)
        ttk.Button(parent, text="📅 Pick", command=lambda k=key: self._pick(k)) \
            .grid(row=row, column=col + 1, sticky="e", pady=5)

    def _pick(self, key):
        chosen = pick_datetime(self, self._var(key).get())
        if chosen:
            self._var(key).set(fmt_dt(chosen))

    def _set_default_dates(self):
        start = datetime.now().replace(second=0, microsecond=0) + timedelta(hours=1)
        self._var("start_datetime").set(fmt_dt(start))
        self._var("end_datetime").set(fmt_dt(start + timedelta(hours=4)))

    # -- activities ---------------------------------------------------------
    def _refresh_tree(self):
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        for a in self.activities:
            s, e = a.get("start_datetime"), a.get("end_datetime")
            dur = ""
            if s and e:
                mins = (e - s).total_seconds() / 60
                dur = f"{mins:.0f} min · {mins/60:.2f} h · {mins/1440:.2f} d"
            self.tree.insert("", "end", values=(
                a.get("activity_name", ""), a.get("ci_name", ""),
                fmt_dt(s), fmt_dt(e), dur))

    def _add_activity(self):
        dlg = ActivityDialog(self)
        if dlg.result:
            self.activities.append(dlg.result)
            self._refresh_tree()

    def _add_from_form(self):
        try:
            start = parse_entry(self._var("start_datetime").get())
            end = parse_entry(self._var("end_datetime").get())
        except ValueError as exc:
            messagebox.showwarning("Invalid date/time", str(exc))
            return
        self.activities.append({
            "activity_name": self._var("activity_name").get().strip(),
            "ci_name": self._var("ci_name").get().strip(),
            "start_datetime": start, "end_datetime": end,
        })
        self._refresh_tree()

    def _selected_index(self):
        sel = self.tree.selection()
        return self.tree.index(sel[0]) if sel else None

    def _edit_activity(self):
        idx = self._selected_index()
        if idx is None:
            messagebox.showinfo("No selection", "Select a split activity first.")
            return
        dlg = ActivityDialog(self, self.activities[idx])
        if dlg.result:
            self.activities[idx] = dlg.result
            self._refresh_tree()

    def _delete_activity(self):
        idx = self._selected_index()
        if idx is None:
            messagebox.showinfo("No selection", "Select a split activity first.")
            return
        del self.activities[idx]
        self._refresh_tree()

    # -- template / actions -------------------------------------------------
    def _populate_template_dropdown(self, select_path=None):
        entries = list(xlt.list_templates())
        known = {e["path"] for e in entries}
        for path in self._custom_template_paths:
            if path not in known and os.path.isfile(path):
                kind = "xml" if path.lower().endswith(".xml") else "excel"
                entries.append({"display": os.path.basename(path), "path": path,
                                "kind": kind})
                known.add(path)
        # unique display labels (guards against same-named files)
        by_display, displays = {}, []
        for e in entries:
            disp = e["display"]
            if disp in by_display:
                disp = f"{os.path.basename(os.path.dirname(e['path']))} / {disp}"
            e = dict(e, display=disp)
            by_display[disp] = e["path"]
            displays.append(disp)
        self._template_entries = entries
        self._template_by_display = by_display
        if hasattr(self, "template_combo"):
            self.template_combo["values"] = displays
        chosen = select_path or self.template_path_var.get().strip() or \
            xlt.default_template_path(entries)
        display = next((d for d in displays if by_display.get(d) == chosen),
                       displays[0] if displays else "")
        self.template_choice_var.set(display)
        self.template_path_var.set(by_display.get(display, ""))

    def _on_template_selected(self, _event=None):
        path = self._template_by_display.get(self.template_choice_var.get(), "")
        self.template_path_var.set(path)

    def _selected_template_path(self):
        path = self._template_by_display.get(self.template_choice_var.get(), "")
        return (path or self.template_path_var.get().strip()) or None

    def _refresh_templates(self):
        self._populate_template_dropdown()
        n = len(self._template_entries)
        self.status.config(text=f"Template list refreshed — {n} template(s) found "
                                f"in {xlt.TEMPLATES_DIR}")

    def _browse_template(self):
        path = filedialog.askopenfilename(
            title="Select a template file",
            filetypes=[("Excel template", "*.xlsx *.xlsm"),
                       ("XML template", "*.xml"),
                       ("All files", "*.*")],
            initialdir=BASE_DIR)
        if path:
            if path not in self._custom_template_paths:
                self._custom_template_paths.append(path)
            self._populate_template_dropdown(select_path=path)

    def _clear(self):
        for v in self._vars.values():
            v.set("")
        self.activities.clear()
        self._refresh_tree()
        self._set_default_dates()
        self.status.config(text="Form cleared.")

    def _collect_form(self):
        form = {k: v.get().strip() for k, v in self._vars.items()}
        form["start_datetime"] = parse_entry(form.get("start_datetime", ""))
        form["end_datetime"] = parse_entry(form.get("end_datetime", ""))
        return form

    def _generate(self):
        try:
            form = self._collect_form()
        except ValueError as exc:
            messagebox.showwarning("Invalid date/time", str(exc))
            return
        errors = mt.validate_form(form, self.activities)
        for required in ("activity_name", "ci_name"):
            if not self.activities and not form.get(required):
                errors.append(f"{'Activity Name' if required == 'activity_name' else 'CI Name'} is required.")
        if errors:
            messagebox.showwarning("Please fix the following",
                                   "• " + "\n• ".join(errors))
            return
        template = self._selected_template_path()
        if not template or not os.path.isfile(template):
            messagebox.showwarning(
                "No template selected",
                "Please choose a template from the dropdown (section 4), "
                "or drop a .xlsx template into the templates folder and "
                "click Refresh.")
            return
        is_xlsm = template.lower().endswith(".xlsm")
        default_name = mt.suggest_filename(form)
        if is_xlsm:
            default_name = os.path.splitext(default_name)[0] + ".xlsm"
        out_path = filedialog.asksaveasfilename(
            title="Save Excel Runbook",
            initialfile=default_name,
            initialdir=os.path.join(BASE_DIR, "output"),
            defaultextension=(".xlsm" if is_xlsm else ".xlsx"),
            filetypes=[("Excel macro workbook", "*.xlsm")] if is_xlsm
                      else [("Excel workbook", "*.xlsx")])
        if not out_path:
            return
        detail = ""
        try:
            if template.lower().endswith(".xml"):
                saved = mt.generate_workbook(form, activities=self.activities or None,
                                             template_path=template, output_path=out_path)
            else:
                saved, stats = xlt.apply_excel_template(
                    template, form, activities=self.activities or None,
                    output_path=out_path)
                detail = ("\n\nFilled from your pre-existing template:\n"
                          f"• {stats['placeholders']} placeholder(s) replaced\n"
                          f"• {stats['label_fills']} labelled cell(s) filled\n"
                          f"• {stats['activity_rows']} activity row(s) written\n"
                          f"• {stats['sheets']} sheet(s) processed")
        except Exception as exc:  # error-free UX: never crash, always explain
            messagebox.showerror("Generation failed", f"{type(exc).__name__}: {exc}")
            return
        self.status.config(text=f"Created: {saved}")
        if messagebox.askyesno("Done ✓",
                               f"Runbook created:\n{saved}{detail}\n\nOpen its folder now?"):
            try:
                os.startfile(os.path.dirname(saved))  # Windows Explorer
            except Exception:
                subprocess.run(["explorer", os.path.dirname(saved)], check=False)

    # -- entry point ---------------------------------------------------------
    def run(self):
        self.mainloop()


def main():
    app = RunbookApp()
    app.run()


if __name__ == "__main__":
    main()
