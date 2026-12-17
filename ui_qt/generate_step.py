"""
Generate step (tkinter 'Generate Updated Word Report' + 'Generate نهائى only'): what will be written, the two
buttons, and the results of the last run (tkinter show_results_window) as cards on the page.
"""
import os

from PySide6.QtCore import QPoint, Qt, QTimer
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QPushButton, QScrollArea, QVBoxLayout, QWidget

import main as core

from . import job as jobs
from .theme import ltr
from .widgets import SeverityCard, card, label, page_shell, pill, shadow

# result line kind -> (prefix, colour, bold, size px, background) - main._RESULT_STYLES in the window's look
_PX = {9: 11, 10: 12, 11: 13}
STATE_PILL = {"ok": ("ok", "✓  OK"), "warn": ("check", "⚠  To check"), "fail": ("warn", "⛔  Failed")}
STATE_BAR = {"ok": "#0F5C7E", "warn": "#B25900", "fail": "#C62828"}


def result_line(kind: str, text: str) -> QLabel:
    prefix, color, font, *bg = core._RESULT_STYLES.get(kind, ("", "#333333", ("Segoe UI", 10)))
    lab = QLabel(ltr(prefix.strip() + ("  " if prefix.strip() else "") + text))
    lab.setWordWrap(True)
    lab.setTextInteractionFlags(Qt.TextSelectableByMouse)
    weight = 700 if "bold" in font else 400
    style = f"color: {color}; font-size: {_PX.get(font[1], 12)}px; font-weight: {weight};"
    if bg:
        style += f"background: {bg[0]}; border-radius: 7px; padding: 5px 10px;"
    if kind == "folder":
        style += "padding-left: 26px;"
    elif kind == "label":
        style += "padding-top: 6px;"
    elif kind not in ("file", "ok") and not bg:
        style += "padding-left: 2px;"
    lab.setStyleSheet(style)
    return lab


def result_section(sec: dict) -> QFrame:
    """One section of the results (tkinter: a coloured title bar, then the files, then the other lines)."""
    frame, lay = card()
    lay.setSpacing(6)
    head = QHBoxLayout()
    bar = QFrame()
    bar.setFixedSize(5, 24)
    bar.setStyleSheet(f"background: {STATE_BAR.get(sec.get('state', 'ok'))}; border-radius: 2px;")
    head.addWidget(bar)
    head.addSpacing(6)
    head.addWidget(label(sec["title"], "cardTitle"))
    head.addStretch(1)
    kind, text = STATE_PILL.get(sec.get("state", "ok"), STATE_PILL["ok"])
    head.addWidget(pill(text, kind))
    lay.addLayout(head)
    if sec.get("subtitle"):
        lay.addWidget(label(sec["subtitle"], "cardSub", wrap=True))
    items = core._merge_repeats(sec["items"])
    files = [it for it in items if it[0] == "file"]
    others = [it for it in items if it[0] != "file"]
    for k, t in files:
        lay.addWidget(result_line(k, t))
    if files and others:
        lay.addSpacing(4)
    for k, t in others:
        lay.addWidget(result_line(k, t))
    return frame


class GeneratePage(QWidget):
    """run(text, fn) runs the generation in the worker thread (questions and progress come back to the window)."""

    def __init__(self, job: jobs.Job, run):
        super().__init__()
        self.job, self.run = job, run
        page, lay = page_shell("Generate", "The KPI Word report and the final report (نهائى) for the report year.")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(page)

        plan, pl = card("What will be written", "")
        self.plan_box = QVBoxLayout()
        self.plan_box.setSpacing(8)
        pl.addLayout(self.plan_box)
        self.plan_rows = []
        self.why_not = label("", "hint", wrap=True)
        self.why_not.setProperty("kind", "warn")
        pl.addWidget(self.why_not)
        row = QHBoxLayout()
        row.setSpacing(10)
        self.gen_btn = QPushButton("Generate Updated Word Report")
        self.gen_btn.setObjectName("primary")
        shadow(self.gen_btn, blur=16, dy=3, alpha=50)
        self.gen_btn.clicked.connect(self.generate)
        row.addWidget(self.gen_btn)
        self.final_btn = QPushButton("Generate نهائى only")
        self.final_btn.setObjectName("secondary")
        self.final_btn.clicked.connect(self.generate_final)
        row.addWidget(self.final_btn)
        row.addStretch(1)
        pl.addLayout(row)
        lay.addWidget(plan)

        self.results_box = QVBoxLayout()
        self.results_box.setSpacing(14)
        lay.addLayout(self.results_box)
        self.results = []
        self._shown = None  # the result on screen: a new one is scrolled into view
        lay.addStretch(1)
        self.refresh()

    def generate(self):
        self.run("Generating the KPI report…", lambda: jobs.generate_report(self.job))

    def generate_final(self):
        self.run("Updating the final report (نهائى)…", lambda: jobs.generate_final_only(self.job))

    # ---------- show ----------
    def _plan_row(self, what: str, text: str, sub: str = "", kind: str = "") -> QWidget:
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(12)
        name = label(what, "fieldLabel")
        name.setFixedWidth(150)
        name.setAlignment(Qt.AlignLeft | Qt.AlignTop)
        h.addWidget(name)
        v = QVBoxLayout()
        v.setSpacing(1)
        main = label(text, "fileName", wrap=True)
        if kind == "empty":
            main.setProperty("empty", True)
        v.addWidget(main)
        if sub:
            v.addWidget(label(sub, "filePath", wrap=True))
        h.addLayout(v, 1)
        return w

    def refresh(self):
        job = self.job
        for w in self.plan_rows:
            w.setParent(None)
        rows = []
        no_dt = core.no_dt_mode()
        if job.weekly:
            prev = job.prev_report if job.prev_report and os.path.isfile(job.prev_report["path"]) else None
            if prev:
                out = prev["output_path"]
                rows.append(self._plan_row("KPI report", os.path.basename(out),
                                           f"{os.path.basename(os.path.dirname(out))}  ·  last year's report "
                                           f"updated{' (replaces the existing file)' if os.path.exists(out) else ''}"))
            else:
                rows.append(self._plan_row("KPI report", "A new report from the Word template",
                                           os.path.basename(job.word) if job.word else "No Word template chosen"))
            fr = job.final_report
            if fr and os.path.isfile(fr["path"]):
                out = fr["output_path"]
                rows.append(self._plan_row("Final report (نهائى)", os.path.basename(out),
                                           f"{os.path.basename(os.path.dirname(out))}"
                                           f"{'  ·  replaces the existing file' if os.path.exists(out) else ''}"))
            else:
                rows.append(self._plan_row("Final report (نهائى)", "Not found - only the KPI report is made",
                                           kind="empty"))
            data = "Weekly OSS data only (no drive test)" if no_dt else (
                f"Weekly OSS + {os.path.basename(job.dt)}" if job.dt else "Weekly OSS + Drive Test (not loaded)")
            rows.append(self._plan_row("Data", data, f"Report type: {job.template_name or core.active_template()}"))
        else:
            rows.append(self._plan_row("KPI report", "Choose the Weekly OSS file in Files first.", kind="empty"))
        for w in rows:
            self.plan_box.addWidget(w)
        self.plan_rows = rows

        ready, why = jobs.generate_ready(job)
        self.gen_btn.setEnabled(ready)
        self.why_not.setText(why)
        self.why_not.setVisible(bool(why))
        self.final_btn.setEnabled(bool(job.final_report))

        for w in self.results:
            w.setParent(None)
        self.results = []
        r = job.result
        if r:
            states = {sec["state"] for sec in r["sections"]}
            kind = "problem" if "fail" in states else "caution" if "warn" in states or "⚠" in r["intro"] else "ok"
            head = SeverityCard(kind, "", title=r["intro"].lstrip("✓⛔ ").strip())
            self.results.append(head)
            self.results += [result_section(sec) for sec in r["sections"]]
        for w in self.results:
            self.results_box.addWidget(w)
        if r is not None and r is not self._shown:
            QTimer.singleShot(60, self._scroll_to_results)
        self._shown = r

    def _scroll_to_results(self):
        if not self.results:
            return
        scroll = self.findChild(QScrollArea)
        y = self.results[0].mapTo(scroll.widget(), QPoint(0, 0)).y()
        scroll.verticalScrollBar().setValue(max(0, y - 16))
