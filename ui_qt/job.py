"""
The job being worked on, and the Files-step logic (tkinter Step 1 in main.py, TelecomReportGUI):
load the Weekly file, find last year's KPI and final reports, the Drive Test file, the report type and the year.

Same rules as the tkinter app: every decision is made by main.py's own functions. This module only keeps the
results in a Job object instead of in tkinter widgets, so it can run in a worker thread (no widgets touched here).
Questions the logic asks mid-way (a column it cannot match, call events logged twice) go to `job.ui`, the
window's QtAsker (main.ask_column / main.choose_call_counting).
"""
import os
from dataclasses import dataclass, field

import config
import main as core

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
