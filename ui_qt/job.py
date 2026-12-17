"""
The job being worked on, and the Files-step logic (tkinter Step 1 in main.py, TelecomReportGUI):
load the Weekly file, find last year's KPI and final reports, the Drive Test file, the report type and the year.

Same rules as the tkinter app: every decision is made by main.py's own functions. This module only keeps the
results in a Job object instead of in tkinter widgets, so it can run in a worker thread (no widgets touched here).
Questions the logic asks mid-way (a column it cannot match, call events logged twice) go to `job.ui`, the
window's QtAsker (main.ask_column / main.choose_call_counting).
"""
import os
import tempfile
import traceback
from dataclasses import dataclass, field

import config
import google_earth
import main as core
import outlook_mail

AUTO = None  # the Auto choice for the output year and the report type


@dataclass
class Notice:
    """One card of the Files step: kind (ok / check / info), title, text, detail lines [(style, text)]."""
    kind: str
    title: str
    text: str = ""
    lines: list = field(default_factory=list)


@dataclass
class Job:
    weekly: str = ""
    dt: str = ""
    word: str = ""
    target_idx: int = AUTO       # output year chosen (index in PREVIOUS_REPORT 'ordinals'), AUTO = next year
    template_choice: str = AUTO  # report type chosen ('2G-3G' / '2G-4G'), AUTO = detected
    weekly_sheets: list = field(default_factory=list)
    weekly_sheet: str = ""
    dt_sheet_names: list = field(default_factory=list)
    dt_sheets: dict = field(default_factory=dict)  # DT_CONFIG sheet key -> sheet name
    prev_report: dict = None   # {path, output_path, note}, as in the tkinter app
    final_report: dict = None
    prev_notice: Notice = None
    final_notice: Notice = None
    dt_state: tuple = ("", "")  # (pill kind, pill text): ('ok', 'Autofilled') ...
    dt_message: str = ""        # extra line under the DT file (not found / renamed)
    template_name: str = ""
    template_why: str = ""
    template_note: tuple = None  # (style, text): Word template switched / not found
    status: tuple = ("Ready. Choose the Weekly OSS file to begin.", "note")  # (text, kind) for the status bar
    errors: list = field(default_factory=list)  # [(title, message)] to show in a message box
    metrics: dict = None       # {path, metrics, flags, warnings, checks, template} of the loaded DT file
    metrics_error: str = ""    # why the metrics could not be read
    show_metrics: bool = False  # a new DT file was loaded: show the Metrics step (tkinter opened its window)
    ui: object = None           # asks the questions (QtAsker); None = no questions
    ge_notice: Notice = None    # result of the last Google Earth export / screenshot
    result: dict = None         # last Generate run: {title, intro, sections} (tkinter show_results_window)
    period_warnings: list = field(default_factory=list)  # final-report periods that do not match the Weekly data
    period_fixed: list = field(default_factory=list)     # [(final path, changes)] after 'Use the Weekly dates'
    reply_notice: Notice = None  # result of the last 'Open Reply-All'
    dl_message: tuple = ("", "")  # (text, style) of the Download step's last message
    dl_report: list = None      # the download's report lines (tkinter _show_dl_report)
    dl_result: dict = None      # multi-year results {title, sections, footer, intro, failed}
    capture_queue: list = field(default_factory=list)  # multi-year: [{idx, kmz, png}] screenshots still to take

    # ---------- small helpers ----------
    @property
    def folder(self) -> str:
        return os.path.dirname(os.path.abspath(self.weekly)) if self.weekly else ""

    def has_weekly(self) -> bool:
        return bool(self.weekly) and os.path.isfile(self.weekly)

    def want_idx(self, folder: str):
        """Output year used to pick last year's file: the chosen ordinal, else the job folder's own ordinal."""
        if self.target_idx is not None:
            return self.target_idx
        hit = core.find_ordinal(os.path.basename(folder))
        return hit[1] if hit else None

    def output_folder(self) -> str:
        """Name of the 'Edited - السنة X' folder the reports go to ('' before the Weekly file is loaded)."""
        for rep in (self.prev_report, self.final_report):
            if rep:
                return os.path.basename(os.path.dirname(rep["output_path"]))
        return ""


# ---------- Weekly file ----------
def load_weekly(job: Job, path: str, dt_path: str = None):
    """tkinter load_weekly: the Weekly file, then last year's KPI report, the DT file and the final report."""
    try:
        sheets = core.excel_file(path).sheet_names
    except Exception as e:
        job.errors.append(("File Read Error", f"Could not read sheets:\n{e}"))
        return
    job.weekly = path
    job.result, job.ge_notice, job.reply_notice = None, None, None  # the last job's results
    job.weekly_sheets = list(sheets)
    job.weekly_sheet = core.match_sheet(sheets, "WEEKLY_CONFIG", "sheet_name")[0]
    find_previous_report(job)  # last year's KPI report decides the report type (2G-3G / 2G-4G)
    if core.no_dt_mode():
        job.dt = ""
        update_template(job)
    elif dt_path and load_dt(job, dt_path):
        job.dt_state = ("ok", "✓ Downloaded")
    else:
        autofill_dt(job)
    find_final_report(job)


def refresh_reports(job: Job):
    """The output year changed: last year's reports, the report type and the final report again."""
    if job.has_weekly():
        find_previous_report(job)
        update_template(job, reload=True)
        find_final_report(job)


# ---------- Last year's KPI report ----------
def find_previous_report(job: Job):
    """tkinter try_find_previous_report."""
    job.prev_report, job.prev_notice = None, None
    if not getattr(config, "PREVIOUS_REPORT", {}).get("enabled", False):
        return
    folder = job.folder
    try:
        best, valid, n_name_hits = core.find_previous_report(folder, exclude_paths=[job.word],
                                                             want_idx=job.want_idx(folder))
    except OSError:
        best, valid, n_name_hits = None, [], 0
    if not best:
        reason = ("no .docx with 'مؤشرات الجودة' in its name" if n_name_hits == 0
                  else f"{n_name_hits} file(s) named 'مؤشرات الجودة' found, but none contain the anchor phrase")
        job.prev_notice = Notice("check", "Previous KPI report NOT found",
                                 f"{reason}. The output will be a new file from the template.")
        return

    output_path, note = core.next_report_path(best, job.target_idx)
    job.prev_report = {"path": best, "output_path": output_path, "note": note}
    lines = [("out", f"→ Output will be a copy of it: {os.path.basename(os.path.dirname(output_path))}\\"
                     f"{os.path.basename(output_path)}")]
    if len(valid) > 1:
        lines.append(("note", f"({len(valid)} matching reports in the folder - using the one before the output year)"))
    if note:
        lines.append(("warn", f"⚠ {note}"))
    try:  # the year words in the part of the report that is kept (up to the anchor phrase)
        doc = core.Document(best)
        text_hits = core.find_text_ordinals(doc, stop_after=core.kept_part_end(doc), target_idx=job.target_idx)
    except Exception:
        text_hits = []
    if text_hits:
        n_change = sum(1 for h in text_hits if h["new"])
        lines.append(("out", f"✎ Year word(s) inside the report: {n_change} will be changed"))
        lines += [("detail", line) for line in core.describe_text_ordinals(text_hits)[:4]]
        if len(text_hits) > 4:
            lines.append(("detail", f"... and {len(text_hits) - 4} more"))
    else:
        lines.append(("note", "(No year ordinal found inside the report text)"))
    needs_check = note or any(not h["new"] for h in text_hits)
    job.prev_notice = Notice("check" if needs_check else "ok", "Previous KPI report",
                             os.path.basename(best), lines)
    update_template(job)


# ---------- Report type (2G-3G / 2G-4G) and Word template ----------
def update_template(job: Job, dt_path: str = None, reload: bool = False) -> bool:
    """
    tkinter update_template: the report type (chosen, else from the KPI report, else from the DT file layout),
    its Word template (same folder) and the sheet names. reload: match the loaded DT file's sheets again when
    the type changed. Returns True if the type changed.
    """
    if job.template_choice:
        name, why = job.template_choice, "chosen by you"
    else:
        kpi = job.prev_report["path"] if job.prev_report else None
        dt = "" if core.no_dt_mode() else (dt_path or job.dt)
        name, why = core.pick_template(kpi, dt if dt and os.path.isfile(dt) else None)
        why = f"auto-selected: {why}"
    changed = core.set_template(name)
    job.template_name, job.template_why, job.template_note = name, why, None
    word = job.word
    new_word = core.template_file_for(word, name) if word else word
    if new_word != word:
        job.word = new_word
        job.template_note = ("out", f"→ Word template switched to {os.path.basename(new_word)}")
    elif word and os.path.basename(word).lower() != core.template_file_name(name).lower():
        job.template_note = ("warn", f"⚠ {core.template_file_name(name)} was not found next to the Word template - "
                                     f"choose it above")
    if changed:
        if job.weekly_sheets:
            job.weekly_sheet = core.match_sheet(job.weekly_sheets, "WEEKLY_CONFIG", "sheet_name")[0]
        match_dt_sheets(job, keep=not (reload and job.dt_sheet_names))
        if reload and job.dt and os.path.isfile(job.dt) and not core.no_dt_mode():
            extract_metrics(job)
    return changed


def set_template_choice(job: Job, choice):
    job.template_choice = choice if choice in config.TEMPLATES else AUTO
    update_template(job, reload=True)


# ---------- Drive Test file ----------
def match_dt_sheets(job: Job, keep: bool = False):
    """One sheet per DT_CONFIG sheet of the report type: matched in the DT file (keep: old choice / default)."""
    old = dict(job.dt_sheets)
    job.dt_sheets = {}
    for key, default_name in config.DT_CONFIG["sheets"].items():
        if job.dt_sheet_names and not keep:
            job.dt_sheets[key] = core.match_sheet(job.dt_sheet_names, "DT_CONFIG", key)[0]
        else:
            job.dt_sheets[key] = old.get(key, default_name)


def load_dt(job: Job, path: str, decide: bool = True) -> bool:
    """
    tkinter load_dt_file without the metrics preview (that is the Metrics step): a file whose name lacks its
    drive test date(s) is renamed first ('X.xlsx' -> 'X (23-9-2026).xlsx'), then its sheets are matched.
    """
    renamed = None
    if decide:
        path, renamed = core.ensure_dt_dated(path)
    try:
        sheets = core.excel_file(path).sheet_names
    except core.ReportAutomationError as e:
        job.errors.append(("Data / Configuration Error", str(e)))
        return False
    except Exception as e:
        job.errors.append(("File Read Error", f"Could not read Drive Test sheets:\n{e}"))
        return False
    job.dt, job.dt_sheet_names = path, list(sheets)
    if decide:
        update_template(job, dt_path=path)
    match_dt_sheets(job)
    job.dt_message = f"✎ Renamed with its drive date: {renamed[1]}" if renamed else ""
    if not extract_metrics(job):
        return False
    if decide:
        job.show_metrics = True
    if renamed:
        job.status = (job.status[0] + f"   ✎ Renamed with its drive date: {renamed[1]}", job.status[1])
    return True


def extract_metrics(job: Job) -> bool:
    """
    The Drive Test values of the loaded file with its chosen sheets (tkinter load_dt_file / Step 3 preview).
    False if they could not be read (the reason is in job.errors and job.metrics_error).
    """
    job.metrics, job.metrics_error = None, ""
    if not job.dt or core.no_dt_mode():
        return True
    selected = dict(job.dt_sheets)
    warnings = []
    try:
        metrics = core.extract_dt_metrics(job.dt, selected, warnings, parent_root=job.ui)
    except core.ReportAutomationError as e:
        job.metrics_error = str(e)
        job.errors.append(("Data / Configuration Error", str(e)))
        job.status = ("The Drive Test values could not be read - see Metrics.", "warn")
        return False
    except Exception as e:
        job.metrics_error = f"Could not read Drive Test sheets:\n{e}"
        job.errors.append(("File Read Error", job.metrics_error))
        job.status = ("The Drive Test values could not be read - see Metrics.", "warn")
        return False
    job.dt_sheets.update(selected)  # the 2G-4G reader may have used another sheet
    flags = [w for w in dict.fromkeys(warnings) if w.startswith(core.RED_FLAG)]
    rest = [w for w in dict.fromkeys(warnings) if not w.startswith(core.RED_FLAG)]
    job.metrics = {"path": job.dt, "metrics": metrics, "flags": flags, "warnings": rest,
                   "checks": core.metric_checks(metrics), "template": core.active_template()}
    if flags:
        job.status = (f"🚩 RED FLAG - {len(flags)} call rate(s) above "
                      f"{config.DT_CONFIG['thresholds'].get('red_flag_pct', 10):g}%, see Metrics", "warn")
    elif rest:
        job.status = (f"Loaded with {len(rest)} column fallback notice(s), see Metrics.", "check")
    else:
        job.status = ("Drive Test report loaded and its metrics read.", "info")
    return True


def autofill_dt(job: Job):
    """tkinter try_autofill_dt: the Drive Test file next to the Weekly file (the latest drive day)."""
    try:
        dt_path, n_candidates = core.find_dt_file_near(job.weekly)
    except OSError:
        dt_path, n_candidates = None, 0
    if not dt_path:
        msg = ("No other Excel files found next to the Weekly report." if n_candidates == 0
               else f"Checked {n_candidates} Excel file(s) in the folder - none look like a Drive Test report.")
        job.dt_state, job.dt_message = ("check", "Not found"), msg
        job.status = (msg + " Please choose it yourself.", "check")
        return
    if load_dt(job, dt_path):
        job.dt_state = ("ok", "✓ Autofilled")
        if not (job.metrics and job.metrics["flags"]):  # a red flag stays the message
            job.status = (f"Drive Test report autofilled: {os.path.basename(job.dt)}", "ok")


def choose_dt(job: Job, path: str):
    """tkinter browse_dt: a DT file chosen by hand turns 'No Drive Test' off."""
    if core.no_dt_mode():
        core.set_no_dt(False)
    if load_dt(job, path):
        job.dt_state = ("ok", "✓ Chosen")


def set_no_dt(job: Job, on: bool):
    """tkinter toggle_no_dt: switch the Word template (…_no_kpi.docx) and the DT file."""
    core.set_no_dt(on)
    if on:
        job.dt, job.dt_message = "", ""
        job.metrics, job.metrics_error = None, ""
        job.dt_state = ("info", "Not needed")
        job.status = ("No Drive Test: the report is made from the Weekly data only.", "info")
        update_template(job)
    else:
        job.dt_state = ("", "")
        update_template(job)
        if job.has_weekly() and not job.dt:
            autofill_dt(job)


# ---------- Word template ----------
def set_word(job: Job, path: str):
    """tkinter browse_word: remembered for the next start (user_settings.json, shared with the tkinter app)."""
    job.word = path
    core.save_user_setting("word_template_path", path)


def restore_word(job: Job):
    last = core.load_user_settings().get("word_template_path", "")
    if last and os.path.isfile(last):
        job.word = last


# ---------- Last year's final report (تقرير نهائى) ----------
def find_final_report(job: Job):
    """tkinter try_find_final_report."""
    job.final_report, job.final_notice = None, None
    if not getattr(config, "FINAL_REPORT", {}).get("enabled", False):
        return
    folder = job.folder
    try:
        best, valid, reason = core.find_final_report(folder, want_idx=job.want_idx(folder))
    except OSError as e:
        best, valid, reason = None, [], str(e)
    if not best:
        job.final_notice = Notice("check", "Final report (نهائى) NOT found", f"{reason}.")
        return
    output_path, note = core.next_report_path(best, job.target_idx)
    job.final_report = {"path": best, "output_path": output_path, "note": note}
    lines = [("out", f"→ Output: {os.path.basename(os.path.dirname(output_path))}\\{os.path.basename(output_path)}")]
    if len(valid) > 1:
        lines.append(("note", f"({len(valid)} final reports in the folder - using the one before the output year)"))
    golive = core.golive_info(best)
    if golive:
        hit = core.find_ordinal(os.path.basename(output_path))
        if hit:
            s, e = core.golive_period(golive, hit[1])
            lines.append(("new", f"🆕 First-year job: went live on {core._d(golive)} - the year runs "
                                 f"{core._d(s)} → {core._d(e)}  (السنة {config.PREVIOUS_REPORT['ordinals'][hit[1]]})"))
    if note:
        lines.append(("warn", f"⚠ {note}"))
    job.final_notice = Notice("check" if note else "ok", "Final report (نهائى)", os.path.basename(best), lines)


# ---------- The report year (header badge) ----------
def report_year(job: Job) -> dict:
    """
    tkinter _update_year_banner: {state: 'none' | 'ok' | 'fail', name, dates, text}. From the output names;
    both reports must agree.
    """
    ordinals = config.PREVIOUS_REPORT["ordinals"]
    years = {}
    for label, rep in (("KPI report", job.prev_report), ("final report", job.final_report)):
        hit = core.find_ordinal(os.path.basename(rep["output_path"])) if rep else None
        if hit:
            years[label] = hit[1]
    if not years:
        return {"state": "none"}
    if len(set(years.values())) > 1:
        return {"state": "fail", "name": "DIFFERENT years",
                "text": "   |   ".join(f"{k}: السنة {ordinals[v]}" for k, v in years.items())}
    idx = next(iter(years.values()))
    dates = ""
    golive = core.golive_info(job.final_report["path"]) if job.final_report else None
    if golive:
        s, e = core.golive_period(golive, idx)
        dates = f"{core._d(s)}  →  {core._d(e)}"
    return {"state": "ok", "name": f"السنة {ordinals[idx]}", "dates": dates}


def files_state(job: Job) -> tuple:
    """Sidebar status of the Files step: ('done' | 'check' | 'pending', hint)."""
    if not job.has_weekly():
        return "pending", "Choose the Weekly file"
    if not job.word or not os.path.isfile(job.word):
        return "check", "Word template missing"
    if not job.dt and not core.no_dt_mode():
        return "check", "Drive test missing"
    notices = [n for n in (job.prev_notice, job.final_notice) if n]
    if any(n.kind != "ok" for n in notices) or report_year(job)["state"] == "fail" or \
            (job.template_note and job.template_note[0] == "warn"):
        return "check", "Something to check"
    return "done", "Weekly · DT · template"


# ---------- Sheets step (tkinter Step 2: Target Excel Sheets) ----------
def sheet_known(section: str, key: str, name: str) -> bool:
    """True if the sheet name is a known one (config.py or confirmed before); else it is a guess, and the review
    window asks about it at Generate time."""
    name = (name or "").strip().lower()
    return any(n.strip().lower() == name for n in core.sheet_names_for(section, key))


def _sheet_state(section: str, key: str, chosen: str, available: list) -> str:
    if not available:
        return "nofile"
    if chosen not in available:
        return "absent"
    return "known" if sheet_known(section, key, chosen) else "guessed"


def sheet_rows(job: Job) -> dict:
    """
    What the Sheets step shows: {'weekly': row, 'dt': [row, ...]}, row = {section, key, label, options, chosen,
    state}; state: 'known' / 'guessed' / 'absent' (not in the file) / 'nofile'.
    """
    weekly = {"section": "WEEKLY_CONFIG", "key": "sheet_name",
              "label": f"Weekly OSS data  ·  {len(config.WEEKLY_CONFIG['charts'])} charts",
              "options": job.weekly_sheets, "chosen": job.weekly_sheet or config.WEEKLY_CONFIG["sheet_name"]}
    weekly["state"] = _sheet_state("WEEKLY_CONFIG", "sheet_name", weekly["chosen"], job.weekly_sheets)
    labels = config.DT_CONFIG.get("sheet_labels", {})
    dt = []
    for key, default_name in config.DT_CONFIG["sheets"].items():
        text = labels.get(key, key).strip().rstrip(":")
        text = text[5:] if text.startswith("DT - ") else text
        text = text[:-6] if text.endswith(" Sheet") else text
        chosen = job.dt_sheets.get(key, default_name)
        dt.append({"section": "DT_CONFIG", "key": key, "label": text, "options": job.dt_sheet_names,
                   "chosen": chosen, "state": _sheet_state("DT_CONFIG", key, chosen, job.dt_sheet_names)})
    return {"weekly": weekly, "dt": dt}


def set_sheet(job: Job, section: str, key: str, name: str):
    if section == "WEEKLY_CONFIG":
        job.weekly_sheet = name
    else:
        job.dt_sheets[key] = name


def sheets_state(job: Job) -> tuple:
    """Sidebar status of the Sheets step: ('done' | 'check' | 'pending', hint)."""
    if not job.has_weekly():
        return "pending", "Weekly + DT sheets"
    rows = sheet_rows(job)
    use = [rows["weekly"]] + ([] if core.no_dt_mode() or not job.dt else rows["dt"])
    absent = sum(1 for r in use if r["state"] == "absent")
    guessed = sum(1 for r in use if r["state"] == "guessed")
    if absent:
        return "check", f"{absent} sheet(s) not in the file"
    if guessed:
        return "check", f"{guessed} guessed sheet(s)"
    if not job.dt and not core.no_dt_mode():
        return "check", "No Drive Test file yet"
    return "done", "All sheets known"


# ---------- Metrics step (tkinter Step 3 + the big metrics window) ----------
def metrics_state(job: Job) -> tuple:
    """Sidebar status of the Metrics step: ('done' | 'check' | 'fail' | 'pending', hint)."""
    if core.no_dt_mode() and job.has_weekly():
        return "done", "Not needed (no drive test)"
    if job.metrics_error:
        return "fail", "Could not be read"
    m = job.metrics
    if not m:
        return "pending", "Drive test values"
    n_bad = sum(1 for c in m["checks"] if c[3] is False)
    if m["flags"]:
        return "fail", f"🚩 {len(m['flags'])} red flag(s)"
    if n_bad:
        return "fail", f"{n_bad} above the thresholds"
    if any(c[3] is None for c in m["checks"]) or any(not w.startswith(core.MINOR) for w in m["warnings"]):
        return "check", "Something to check"
    return "done", "All within the thresholds"


# ---------- Google Earth Map step (tkinter Step 4) ----------
def job_output_dir(job: Job, job_folder: str, create: bool = False) -> str:
    """tkinter _job_output_dir: the same 'Edited - السنة X' folder as this job's reports."""
    for r in (job.prev_report, job.final_report):
        if r and os.path.normcase(os.path.dirname(os.path.dirname(r["output_path"]))) == \
                os.path.normcase(os.path.abspath(job_folder)):
            path = os.path.dirname(r["output_path"])
            break
    else:
        path = core.output_dir(job_folder)
    if create:
        os.makedirs(path, exist_ok=True)
    return path


def confirm_names(job: Job, build_checks) -> bool:
    """tkinter _confirm_names: the review window for sheet / column names not known yet. False = cancelled."""
    for _ in range(3):  # again after a sheet change: that sheet's columns are checked too
        try:
            guesses = core.find_match_guesses(build_checks())
        except Exception:
            return True  # the normal run reports any real file problem
        if not guesses:
            return True
        chosen = core.review_match_guesses(job.ui, guesses)
        if chosen is None:
            job.status = ("Cancelled - the new sheet/column names were not confirmed.", "check")
            return False
        for g, name in chosen:
            if g["type"] == "sheet":
                _set_sheet(job, g, name)
    return True


def _set_sheet(job: Job, g: dict, name: str):
    """tkinter _set_sheet_var: a sheet confirmed in the review window is selected if it is the loaded file's."""
    if g["section"] == "WEEKLY_CONFIG":
        if os.path.basename(job.weekly) in g["files"]:
            job.weekly_sheet = name
    elif g["key"] in job.dt_sheets and os.path.basename(job.dt) in g["files"]:
        job.dt_sheets[g["key"]] = name


def _ge_lines(lines: list) -> list:
    """'✓ ...' / '⚠ ...' / '→ ...' result lines -> [(style, text)] for a notice card."""
    return [("warn" if t.startswith("⚠") else "new" if t.startswith("→") else "out", t) for t in lines]


def export_google_earth(job: Job):
    """
    tkinter export_google_earth (button ①): the 2G points -> '<job> السنة X.txt' and the EDITED .kmz (points
    inside the main folder, green / red by the threshold) in the output folder, then opens Google Earth Pro.
    """
    dt_path = job.dt
    if not dt_path or not os.path.isfile(dt_path):
        job.errors.append(("No Drive Test File", "Please select (or autofill) the Drive Test Excel file first."))
        return
    folder = os.path.dirname(os.path.abspath(dt_path))
    folder_name = os.path.basename(folder)
    if not confirm_names(job, lambda: core.match_checks(dt=dt_path, metrics=False,
                                                         dt_sheets={"rx_2g": job.dt_sheets["rx_2g"]})):
        return
    sheet = job.dt_sheets["rx_2g"]
    warnings_list = []
    try:
        points = core.extract_2g_points(dt_path, sheet, warnings_list, parent_root=job.ui)
        year, year_note = core.detect_drive_test_year(points)
        out_hit = core.find_ordinal(os.path.basename(job_output_dir(job, folder)))
        txt_name = core.txt_export_name(folder_name, year, out_hit[1] if out_hit else None)
        lines = []

        # 1. The original .kmz, with exactly ONE main folder (stop otherwise)
        sources = google_earth.find_source_kmz(folder)
        if len(sources) != 1:
            reason = "No original .kmz" if not sources else f"{len(sources)} original .kmz files"
            src = job.ui.ask_open_file(f"{reason} found - select the ORIGINAL .kmz to use", folder,
                                       "Google Earth KMZ (*.kmz)") if job.ui else ""
            if not src:
                job.ge_notice = Notice("check", "Cancelled", "No .kmz selected - nothing was exported.")
                return
        else:
            src = sources[0]
        try:
            main_folder = google_earth.get_main_folder(src)
        except google_earth.KmzStructureError as e:
            job.ge_notice = Notice("warn", "Stopped - nothing was exported", str(e))
            job.errors.append(("KMZ Structure Problem", f"{e}\n\nOperation stopped - nothing was exported."))
            return

        # 2. Tab-delimited .txt named with the year (in the output folder)
        out_dir = job_output_dir(job, folder, create=True)
        txt_path = os.path.join(out_dir, txt_name)
        points.to_csv(txt_path, sep="\t", index=False, encoding="utf-8")
        lines.append(f"✓ Exported {len(points)} points → {txt_name}")
        if year_note:
            lines.append(f"⚠ {year_note}")

        # 3. EDITED .kmz: the points inside the main folder (like Google Earth's .txt import)
        out_kmz = os.path.join(out_dir, os.path.basename(google_earth.edited_kmz_path(src)))
        threshold = config.DT_CONFIG["thresholds"]["rx_min_dbm"]
        try:
            counts = google_earth.build_edited_kmz(src, core.points_to_records(points), threshold, out_kmz, txt_name)
        except PermissionError:
            raise core.ReportAutomationError(
                f"Could not write:\n{out_kmz}\n\nIt may be open/locked (e.g. by Google Earth). Close it and try again.")
        where = f"inside folder '{main_folder}'" if main_folder else "at the top level (the .kmz has no folder)"
        lines.append(f"✓ {os.path.basename(out_kmz)}: '{txt_name}' added {where} - "
                     f"{counts['good']} green ≥ {threshold:g} dBm, {counts['bad']} red < {threshold:g} dBm")
        if counts["hidden"]:
            lines.append(f"✓ Older point sets hidden (untick → tick in Google Earth to show them): "
                         f"{', '.join(counts['hidden'])}")
        if not main_folder:
            warnings_list.append("The .kmz has no main folder - points were added at the top level.")

        # 4. Open in Google Earth Pro (it flies straight to the route)
        google_earth.open_in_google_earth(out_kmz)
        lines.append("→ Opening in Google Earth Pro... When the map looks good, press ② to save the screenshot.")
        lines += [f"⚠ {w}" for w in dict.fromkeys(warnings_list)]
        job.ge_notice = Notice("check" if warnings_list else "ok", "Map exported", "", _ge_lines(lines))
        job.status = ("Map exported and opened in Google Earth Pro.", "ok")
    except core.ReportAutomationError as e:
        job.errors.append(("Google Earth Export Error", str(e)))
    except Exception as e:
        job.errors.append(("Google Earth Export Error", f"{e}\n\nDetails:\n{traceback.format_exc()}"))


def screenshot_path(job: Job, create: bool = False) -> str:
    """Where button ② saves the screenshot: '<output folder>\\<job name>.png' ('' without a DT file)."""
    if not job.dt:
        return ""
    folder = os.path.dirname(os.path.abspath(job.dt))
    return os.path.join(job_output_dir(job, folder, create=create), f"{core.job_base_name(folder)}.png")


def edited_kmz_done(job: Job) -> str:
    """The EDITED .kmz of this job's output folder, if it was made ('' if not)."""
    if not job.dt:
        return ""
    folder = os.path.dirname(os.path.abspath(job.dt))
    out_dir = job_output_dir(job, folder)
    try:
        return next((os.path.join(out_dir, f) for f in os.listdir(out_dir)
                     if f.lower().endswith(".kmz") and "edited" in f.lower()), "")
    except OSError:
        return ""


def ge_state(job: Job) -> tuple:
    """Sidebar status of the Google Earth step."""
    if core.no_dt_mode() and job.has_weekly():
        return "done", "Not needed (no drive test)"
    if not job.dt:
        return "pending", "Export + screenshot"
    png = screenshot_path(job)
    if png and os.path.isfile(png):
        return "done", "Screenshot saved"
    if edited_kmz_done(job):
        return "check", "Screenshot next (②)"
    return "pending", "Export + screenshot"


# ---------- Generate (tkinter run_pipeline / generate_final_only) ----------
def _ask(job: Job, name: str, *args, default=None):
    """A question to the window (job.ui.<name>), or `default` when there is no window."""
    fn = getattr(job.ui, name, None)
    return fn(*args) if fn else default


class Progress:
    """main.ProgressWindow's step / span / close, shown in the window's status bar (job.ui.progress)."""

    def __init__(self, job: Job, title: str):
        self.job, self.value = job, 0.0
        _ask(job, "progress", title, 0.0)

    def step(self, text=None, value=None):
        if value is not None:
            self.value = max(self.value, min(1.0, float(value)))
        _ask(self.job, "progress", text or "", self.value)

    def span(self, start: float, end: float):
        def report(text=None, i=0, n=1):
            self.step(text, start + (end - start) * (i / n if n else 1))
        return report

    def close(self):
        pass


def _overwrite(job: Job, path: str) -> bool:
    return bool(_ask(job, "ask_yes_no", "File Already Exists",
                     f"This file already exists:\n\n{path}\n\nOverwrite it?", default=True))


def _kpi_deliveries(job: Job, folder_name: str):
    """{year idx: info} of the emails that delivered each year's KPIs ({} + a note if Outlook fails)."""
    _ask(job, "progress", "Reading the email thread for the date the KPIs arrived...", None)
    try:
        return core.find_kpi_delivery_dates(folder_name, core.read_outlook_mails()[0])
    except Exception as e:
        return {}, [f"Could not read Outlook for the KPI email date ({e}) - the request dates were left highlighted"]


def run_final_report(job: Job) -> str:
    """tkinter _run_final_report: the EDITED final report. Returns the summary text ('' if none)."""
    fr = job.final_report
    job.period_warnings = []  # shown in their own window by the caller
    if not fr or not os.path.isfile(fr["path"]):
        return ""
    try:
        hit = core.find_ordinal(os.path.basename(fr["output_path"]))
        out_idx = hit[1] if hit else core.report_ordinal(fr["path"])[0]
        if not hit and out_idx is not None:
            out_idx += 1  # name without a year: last year's (text) ordinal + 1
        if job.target_idx is not None:
            out_idx = job.target_idx
        job_folder = os.path.dirname(os.path.abspath(job.weekly.strip() or fr["path"]))
        deliveries, delivery_notes = _kpi_deliveries(job, os.path.basename(job_folder))
        res = core.generate_final_report(fr["path"], fr["output_path"], job.target_idx,
                                         delivery=deliveries.get(out_idx) if out_idx is not None else None,
                                         dt_path=job.dt.strip() or None, no_dt=core.no_dt_mode())
        res["warnings"] += delivery_notes
        saved, problems, notes = core.secure_report_folder(fr["output_path"])
        fr["saved_path"] = saved
        weekly = job.weekly.strip()
        period_text = ""
        if weekly and os.path.isfile(weekly):
            wk = core.excel_details(weekly)
            job.period_warnings = [(os.path.basename(saved), w, (saved, wk["start"], wk["date"]))
                                   for w in core.check_period_vs_weekly(saved, wk["start"], wk["date"])]
            if job.period_warnings:
                period_text = "\n⚠ The period does not match the Weekly data (see the Period Mismatch window)"
        text = (f"Final report (نهائى) saved to:\n{saved}{period_text}\n{core.describe_final_result(res)}\n"
                f"{core.describe_ordinal_check(problems, notes)}")
        return ("⛔ " if problems else "") + text
    except PermissionError:
        return f"✗ Final report NOT saved - the file is open in Word, close it and try again:\n{fr['output_path']}"
    except Exception as e:
        return f"✗ Final report failed: {e}"


def period_fixes(items: list) -> dict:
    """The (final path, weekly start, weekly end) the 'Use the Weekly dates' button can write, per file."""
    fixes = {}
    for it in items:
        if len(it) > 2 and it[2] and it[2][0] and it[2][1] is not None and it[2][2] is not None:
            fixes.setdefault(os.path.normcase(it[2][0]), it[2])
    return fixes


def show_period_warnings(job: Job, items: list) -> bool:
    """tkinter _show_period_warnings: the Period Mismatch window. True if a mismatch is left."""
    job.period_fixed = []
    if not items:
        return False
    job.period_fixed = _ask(job, "ask_period", items, period_fixes(items), default=[]) or []
    return not job.period_fixed


def _period_fix_items(job: Job, only_path: str = None) -> list:
    out = []
    for path, changes in job.period_fixed:
        if only_path and os.path.normcase(path) != os.path.normcase(only_path):
            continue
        out.append(("ok", f"Final report period set to the Weekly dates ({os.path.basename(path)})"))
        out += [("change", f"Period: {c}") for c in changes] or [("warn", "No period found to change")]
    return out


def apply_period_fix(job: Job, sections: list):
    """After 'Use the Weekly dates': each section's 'period does not match' warning -> what was changed."""
    left = {os.path.normcase(p): p for p, _ in job.period_fixed}
    if not left:
        return
    for sec in sections:
        if not any("Period Mismatch window" in t for _, t in sec["items"]):
            continue
        texts = " ".join(t for _, t in sec["items"])
        mine = [k for k, p in left.items() if os.path.basename(p) in texts] or \
               ([next(iter(left))] if len(left) == 1 else [])
        if not mine:
            continue
        sec["items"] = [it for it in sec["items"] if "Period Mismatch window" not in it[1]]
        for k in mine:
            sec["items"] += _period_fix_items(job, left.pop(k))
        if sec.get("state") != "fail":
            sec["state"] = core.items_state(sec["items"])
    for p in left.values():
        sections[-1]["items"] += _period_fix_items(job, p)


def generate_final_only(job: Job):
    """tkinter generate_final_only."""
    fr = job.final_report
    if not fr:
        return
    if os.path.exists(fr["output_path"]) and not _overwrite(job, fr["output_path"]):
        return
    prog = Progress(job, "Updating the final report (نهائى)...")
    summary = run_final_report(job)
    prog.step("Done", 1.0)
    ok = not summary.startswith(("✗", "⛔"))
    period_issue = show_period_warnings(job, job.period_warnings)
    job.status = (("Final report failed / year check failed.", "warn") if not ok else
                  ("Final report generated - but the PERIOD does not match the Weekly data.", "check")
                  if period_issue else ("Final report generated.", "ok"))
    fin = [it for it in core.result_items(summary) if not (it[0] == "label" and "saved to" in it[1])]
    sections = [{"title": "Final report (نهائى)", "state": core.items_state(fin), "items": fin}]
    apply_period_fix(job, sections)
    n_warn = sum(1 for k, _ in sections[0]["items"] if k == "warn")
    intro = ("⛔  Final report NOT generated / year check failed" if not ok else
             f"✓  Final report generated  -  ⚠ {n_warn} thing(s) to check (in red)" if n_warn else
             "✓  Final report generated")
    job.result = {"title": "Final Report (نهائى)", "sections": sections, "intro": intro}


def generate_report(job: Job):
    """tkinter run_pipeline: the KPI Word report (+ the final report), then the results."""
    weekly_path, dt_path, word_path = job.weekly.strip(), job.dt.strip(), job.word.strip()
    no_dt = core.no_dt_mode()
    if no_dt:
        dt_path = ""
    if not weekly_path or not word_path or not (dt_path or no_dt):
        job.errors.append(("Missing Files", "Please select the Weekly OSS file, the Drive Test file (or tick "
                                            "'No Drive Test') and the Word template before running."))
        return
    if no_dt:
        if not job.prev_report and job.template_choice is None:
            name = _ask(job, "ask_report_type")
            if not name:
                return
            job.template_choice = name
            update_template(job, reload=False)
        word_path = job.word.strip()
        if os.path.basename(word_path).lower() != core.template_file_name(core.active_template()).lower():
            job.errors.append(("No Drive Test Template",
                               f"No Drive Test needs the template {core.template_file_name(core.active_template())} "
                               f"(next to the other templates), but Step 1 has:\n{word_path}"))
            return

    if not confirm_names(job, lambda: core.match_checks(weekly_path, job.weekly_sheet, dt_path or None,
                                                         dict(job.dt_sheets))):
        return
    selected_weekly_sheet = job.weekly_sheet
    selected_dt_sheets = dict(job.dt_sheets)

    prev = job.prev_report if (job.prev_report and os.path.isfile(job.prev_report["path"])) else None
    if prev:
        output_path = prev["output_path"]
        if os.path.exists(output_path) and not _overwrite(job, output_path):
            return
    else:
        output_path = core.build_output_path(word_path, dt_path or weekly_path)

    # Final committee report (independent of the Excel data) - generated first, reported at the end
    fr = job.final_report if (job.final_report and os.path.isfile(job.final_report["path"])) else None
    final_note = ""
    job.period_warnings = []
    if fr:
        fr.pop("saved_path", None)
    run_final = bool(fr) and (not os.path.exists(fr["output_path"]) or _overwrite(job, fr["output_path"]))
    prog = Progress(job, "Generating the KPI report" + (" + final report" if run_final else ""))
    if run_final:
        prog.step("Updating the final report (نهائى)...", 0.02)
        final_note = "\n\n" + run_final_report(job)

    warnings_list = []
    try:
        prog.step(f"Reading the Weekly OSS data - {len(config.WEEKLY_CONFIG['charts'])} styled OSS charts "
                  f"({core.active_template()})...", 0.12)
        image_map = core.generate_weekly_charts(weekly_path, selected_weekly_sheet, warnings_list,
                                                parent_root=job.ui,
                                                progress=prog.span(0.15, 0.65 if not no_dt else 0.75))
        if no_dt:
            text_map = {}  # the …_no_kpi template has no drive test placeholders
        else:
            prog.step("Reading the Drive Test metrics...", 0.67)
            text_map = core.extract_dt_metrics(dt_path, selected_dt_sheets, warnings_list, parent_root=job.ui)

        prog.step("Writing the Word report...", 0.8)
        year_changes = []
        if prev:
            filled = core.fill_template(word_path, text_map, image_map)
            year_changes = core.merge_into_previous_report(prev["path"], output_path, filled, warnings_list,
                                                           target_idx=job.target_idx, no_dt=no_dt)
        else:
            core.populate_word_template(word_path, output_path, text_map, image_map)
        # Year safety check: file name = text = 'Edited - السنة X' folder (wrong reports are moved out)
        prog.step("Checking the year in the report and its folder...", 0.92)
        output_path, problems, notes = core.secure_report_folder(output_path)
        final_saved = fr.get("saved_path") if fr else None
        if final_saved and os.path.exists(final_saved) and not problems and \
                os.path.normcase(os.path.dirname(final_saved)) != os.path.normcase(os.path.dirname(output_path)):
            problems.append("The KPI report and the final report (نهائى) ended up in different folders:\n"
                            f"   {os.path.dirname(output_path)}\n   {os.path.dirname(final_saved)}")

        unique_warnings = [w for w in dict.fromkeys(warnings_list) if not w.startswith(core.RED_FLAG)]
        warn_on_fallback = getattr(config, "COLUMN_MATCHING", {}).get("warn_on_fallback", True)
        kpi_items = core.file_items(output_path)
        if year_changes:
            kpi_items.append(("label", "Changes inside the report:"))
            kpi_items += [("warn", c[1:].strip()) if c.startswith("⚠") else ("change", c) for c in year_changes]
        elif prev:
            kpi_items.append(("note", "No year words were changed inside the report text"))
        kpi_items += core.result_items(core.describe_ordinal_check(problems, notes))
        if unique_warnings and warn_on_fallback:
            kpi_items.append(("label", f"Guessed sheets / columns - please check ({len(unique_warnings)}):"))
            kpi_items += [core.warning_item(w) for w in unique_warnings]
        title = "KPI report" + ("  (Weekly data only - no drive test)" if no_dt else "")
        sections = [{"title": title, "state": core.items_state(kpi_items), "items": kpi_items}]
        if final_note.strip():
            fin = [it for it in core.result_items(final_note) if not (it[0] == "label" and "saved to" in it[1])]
            sections.append({"title": "Final report (نهائى)", "state": core.items_state(fin), "items": fin})
        failed = any(sec["state"] == "fail" for sec in sections)
        prog.step("Done", 1.0)

        if failed:
            job.status = ("Generated - but the YEAR CHECK FAILED, see the message.", "warn")
            job.result = {"title": "Year Check Failed", "sections": sections,
                          "intro": "⛔  Report generated - but the YEAR CHECK FAILED (red lines below)"}
            return

        flags = [w for w in dict.fromkeys(warnings_list) if w.startswith(core.RED_FLAG)]
        if flags:
            _ask(job, "show_error", "🚩 RED FLAG - Drive Test calls",
                 "\n\n".join(flags) + "\n\nThe report was generated - check these numbers.")
        period_issue = show_period_warnings(job, job.period_warnings if fr else [])
        apply_period_fix(job, sections)

        n_warn = sum(1 for sec in sections for k, _ in sec["items"] if k == "warn")
        if n_warn:
            job.status = (f"Generated - {n_warn} thing(s) to check, see the red lines.", "check")
            intro = f"✓  Report generated  -  ⚠ {n_warn} thing(s) to check (in red)"
        elif period_issue:
            job.status = ("Generated - but the final report PERIOD does not match the Weekly data.", "check")
            intro = "✓  Report generated  -  the final report period does not match the Weekly data"
        else:
            job.status = ("Success! Report generated.", "ok")
            intro = "✓  Report successfully generated"
        job.result = {"title": "Report Complete", "sections": sections, "intro": intro}

    except core.ReportAutomationError as e:
        job.status = ("Failed: Data validation error.", "warn")
        job.errors.append(("Data / Configuration Error", f"{e}{final_note}"))
    except Exception as e:
        job.status = ("Failed: Unexpected error.", "warn")
        job.errors.append(("Unexpected Error", f"{e}\n\nDetails:\n{traceback.format_exc()}{final_note}"))


def generate_ready(job: Job) -> tuple:
    """(ready, why not) for the Generate button: the files run_pipeline needs."""
    no_dt = core.no_dt_mode()
    if not job.has_weekly():
        return False, "Choose the Weekly OSS file in Files first."
    if not no_dt and not (job.dt and os.path.isfile(job.dt)):
        return False, "Load the Drive Test file in Files (or turn on No drive test)."
    if not (job.word and os.path.isfile(job.word)):
        return False, "Choose the Word template in Files."
    return True, ""


def generate_state(job: Job) -> tuple:
    """Sidebar status of the Generate step."""
    r = job.result
    if r:
        states = {sec["state"] for sec in r["sections"]}
        if "fail" in states:
            return "fail", "Year check failed"
        n = sum(1 for sec in r["sections"] for k, _ in sec["items"] if k == "warn")
        return ("check", f"Generated - {n} to check") if n else ("done", "Generated")
    return ("pending", "Ready to generate") if generate_ready(job)[0] else ("pending", "KPI + final report")


# ---------- Reply (tkinter reply_by_email) ----------
def reply_folder(job: Job) -> str:
    """The job folder the reply is for: the Weekly (or Drive Test) file's folder, '' if none."""
    src = job.weekly.strip() or job.dt.strip()
    return os.path.dirname(os.path.abspath(src)) if src and os.path.isfile(src) else ""


def reply_no_dt(job: Job) -> bool:
    """No drive test: ticked, or no DT file loaded / next to the Weekly file (tkinter reply_by_email)."""
    src = job.weekly.strip() or job.dt.strip()
    dt = job.dt.strip()
    return core.no_dt_mode() or not ((dt and os.path.isfile(dt)) or core.find_dt_file_near(src)[0])


def reply_preview(job: Job) -> dict:
    """What would be attached, without Outlook: {files {label: path or None}, notes, years, no_dt} or {}."""
    folder = reply_folder(job)
    if not folder:
        return {}
    try:
        no_dt = reply_no_dt(job)
        files, notes = core.find_reply_attachments(folder, no_dt=no_dt)
        years = core.find_year_deliverables(folder)
    except Exception as e:
        return {"error": str(e)}
    return {"files": files, "notes": notes, "years": years, "no_dt": no_dt}


def _reply_lines(lines: list) -> list:
    out = []
    for t in lines:
        s = t.strip()
        out.append(("out" if s.startswith("✓") else "warn" if s.startswith("⚠") else "new" if s.startswith("→")
                    else "bad" if s.startswith("✗") else "note" if s.startswith("ℹ") else "detail", t))
    return out


def reply_by_email(job: Job):
    """tkinter reply_by_email: finds the request email in Outlook and opens a Reply-All with the deliverables."""
    src = job.weekly.strip() or job.dt.strip()
    if not src or not os.path.isfile(src):
        job.errors.append(("No Job Folder", "Please select the Weekly OSS (or Drive Test) file first - "
                                            "its folder is the job folder."))
        return
    folder = os.path.dirname(os.path.abspath(src))
    folder_name = os.path.basename(folder)
    try:
        dt = job.dt.strip()
        no_dt = core.no_dt_mode() or not ((dt and os.path.isfile(dt)) or core.find_dt_file_near(src)[0])
        files, notes = core.find_reply_attachments(folder, no_dt=no_dt)
        if no_dt and not core.no_dt_mode():
            notes.append("No Drive Test file in the job folder - the KMZ is attached as received, no screenshot")
        _ask(job, "progress", "Searching Outlook...", None)
        mails, labels = core.read_outlook_mails()
        mail, score, match_note, closest = core.find_request_email(folder_name, mails)

        if mail is None:
            near = "\n".join(f"   • {m['subject'].strip()}  ({s:.0%})" for s, m in closest) or "   (folder is empty)"
            msg = (f"No email in {' / '.join(labels)} matches the folder name:\n   {folder_name}\n\n"
                   f"Closest subjects:\n{near}\n\nRename the folder to match the subject and try again.")
            job.reply_notice = Notice("warn", "Email not found", "", _reply_lines(
                [f"✗ No email in {' / '.join(labels)} matches the folder name:", f"   {folder_name}",
                 "   Closest subjects:"] + ["   " + line for line in near.splitlines()]
                + ["→ Rename the folder to match the subject and try again."]))
            job.status = ("Email not found in Outlook.", "warn")
            _ask(job, "show_warning", "Email Not Found", msg)
            return

        years = core.find_year_deliverables(folder)
        ordinals = config.PREVIOUS_REPORT["ordinals"]
        if years:  # several report years: one .zip per year
            missing = [f"السنة {ordinals[idx]}: {label}" for idx, _, found, _ in years
                       for label, path in found.items() if not path]
            notes = [f"السنة {ordinals[idx]}: {n}" for idx, _, _, ns in years for n in ns]
            listing = "\n".join(f"   • السنة {ordinals[idx]} ({sum(1 for p in found.values() if p)} files) "
                                f"from '{os.path.basename(d)}'" for idx, d, found, _ in years)
            if not _ask(job, "ask_yes_no", "Several Report Years",
                        f"This job has {len(years)} report years - each one will be attached as its own .zip:\n\n"
                        f"{listing}\n\nContinue?", default=False):
                job.reply_notice = Notice("check", "Cancelled", "Nothing was opened.")
                job.status = ("Reply cancelled.", "check")
                return
        else:
            missing = [label for label, path in files.items() if not path]
        if missing and not _ask(job, "ask_yes_no", "Missing Files",
                                "These files were not found in the job folder:\n\n"
                                + "\n".join(f"   • {m}" for m in missing)
                                + "\n\nOpen the Reply-All anyway with the files that were found?", default=False):
            job.reply_notice = Notice("check", "Cancelled", "Missing: " + ", ".join(missing))
            job.status = ("Reply cancelled - files missing.", "check")
            return

        subject = core.strip_mail_prefixes(mail["subject"])
        body_text = (config.OUTLOOK["reply_body"]
                     .replace("{folder_name}", core.job_base_name(folder)).replace("{subject}", subject))
        if years:
            zip_dir = tempfile.mkdtemp(prefix="kpi_zip_")  # Outlook copies the files when attaching
            attachments = [core.zip_year_folder(folder, idx, [p for p in found.values() if p], zip_dir)
                           for idx, _, found, _ in years if any(found.values())]
        else:
            attachments = [p for p in files.values() if p]
        domains = config.OUTLOOK.get("allowed_reply_domains") or ["tra.gov.eg"]  # never send outside
        opened = outlook_mail.open_reply_all(mail["item"], attachments, body_text, allowed_domains=domains,
                                             to_only=config.OUTLOOK.get("reply_to_only") or None)
        domain_txt = " / ".join("@" + d.lstrip("@") for d in domains)

        lines = [f"✓ Reply-All opened for: \"{mail['subject'].strip()}\"",
                 f"   from {mail['sender']} on {mail['received']:%d/%m/%Y %H:%M}  (match {score:.0%})"
                 f"   📁 {' + '.join(mail.get('folders') or [mail.get('folder', '?')])}",
                 f"   Recipients ({domain_txt} only):"]
        lines += [f"      • {k}" for k in opened["kept"]] or ["      (none)"]
        lines.append(f"   Attached {len(attachments)} file(s):")
        lines += [f"      • {os.path.basename(p)}" for p in attachments]
        warn = ([match_note] if match_note else []) + notes + ([f"Missing: {', '.join(missing)}"] if missing else [])
        warn += [n for n in opened.get("notes", []) if "not added" in n]
        lines[2:2] = [f"   ℹ {n}" for n in opened.get("notes", []) if "not added" not in n]
        if opened["removed"]:
            warn.append(f"Removed {len(opened['removed'])} recipient(s) outside {domain_txt}: "
                        + ", ".join(opened["removed"]))
        if not opened["kept"]:
            warn.append(f"No {domain_txt} recipient is left - add the recipients yourself before sending")
        if opened["removed"] or not opened["kept"]:
            _ask(job, "show_warning", "Recipients Checked",
                 (f"Removed from the reply (not {domain_txt}):\n" + "\n".join(f"   ✗ {r}" for r in opened["removed"])
                  + "\n\n" if opened["removed"] else "")
                 + ("Kept:\n" + "\n".join(f"   ✓ {k}" for k in opened["kept"]) if opened["kept"]
                    else f"No {domain_txt} recipient is left - add the recipients yourself before sending."))
        lines += [f"⚠ {w}" for w in warn]
        lines.append("→ Review the email in Outlook and press Send.")
        job.reply_notice = Notice("check" if warn else "ok", "Reply-All opened in Outlook", "",
                                  _reply_lines(lines))
        job.status = ("Reply-All opened - review it in Outlook and press Send.", "check" if warn else "ok")
    except outlook_mail.OutlookError as e:
        job.reply_notice = Notice("warn", "Outlook error", "", _reply_lines([f"✗ {e}"]))
        job.status = ("Outlook error.", "warn")
        _ask(job, "show_error", "Outlook Error", str(e))
    except Exception as e:
        job.reply_notice = Notice("warn", "Outlook error", "", _reply_lines([f"✗ {e}"]))
        job.status = ("Outlook error.", "warn")
        _ask(job, "show_error", "Outlook Error", f"{e}\n\nDetails:\n{traceback.format_exc()}")


def reply_state(job: Job) -> tuple:
    """Sidebar status of the Reply step."""
    n = job.reply_notice
    if n is None:
        return "pending", "Outlook Reply-All"
    return {"ok": ("done", "Reply-All opened"), "check": ("check", n.title),
            "warn": ("fail", n.title)}.get(n.kind, ("pending", "Outlook Reply-All"))
