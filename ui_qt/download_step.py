"""
Download step (tkinter Step 0): download a new job's attachments from Outlook into its own folder (then load it),
or check a job folder for several report years and make them all.
"""
import os

from PySide6.QtCore import QPoint, QTimer
from PySide6.QtWidgets import QFileDialog, QHBoxLayout, QPushButton, QScrollArea, QVBoxLayout, QWidget

import config
import main as core

from . import download
from . import job as jobs
from .generate_step import result_line, result_section
from .widgets import SeverityCard, card, divider, label, page_shell, set_prop, shadow

_MARK = {"✓": "#1E7B34", "⚠": "#B25900", "✗": "#C00000"}


def report_card(lines: list) -> QWidget:
    """tkinter _show_dl_report: the first line is the outcome, 3-space lines are section titles, deeper = items."""
    frame, lay = card()
    lay.setSpacing(4)
    warn = any(line.strip().startswith(("⚠", "✗")) for line in lines)
    first = True
    for line in lines:
        content = line.strip()
        if not content:
            continue
        indent = len(line) - len(line.lstrip(" "))
        mark = content[:1]
        if first:
            w = label(content, "cardTitle", wrap=True)
            w.setStyleSheet(f"color: {'#B25900' if warn else '#0F7B3F'}; font-size: 15px;")
            first = False
        elif indent <= 3:  # a section title
            lay.addSpacing(4)
            lay.addWidget(divider())
            w = label(content, "cardTitle", wrap=True)
            w.setStyleSheet(f"color: {_MARK.get(mark, '#0F5C7E')}; font-size: 13px;")
        else:
            w = label(content, "noticeText", wrap=True)
            w.setStyleSheet(f"color: {_MARK.get(mark, '#333333')}; padding-left: 22px;")
        lay.addWidget(w)
    return frame


class DownloadPage(QWidget):
    def __init__(self, job: jobs.Job, run):
        super().__init__()
        self.job, self.run = job, run
        page, lay = page_shell("Download", "A new job from Outlook, or a job folder with several report years.")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(page)

        dl, dll = card("Download a new job from Outlook",
                       f"Pick an email from {core.mail_folders_text()}; its attachments are saved to a new folder in "
                       f"{core.jobs_month_folder()} named after the subject, then loaded in Files.")
        row = QHBoxLayout()
        row.setSpacing(10)
        b = QPushButton("📥  Download Job Attachments from Outlook…")
        b.setObjectName("primary")
        shadow(b, blur=16, dy=3, alpha=50)
        b.clicked.connect(self.download)
        row.addWidget(b)
        row.addStretch(1)
        dll.addLayout(row)
        self.message = label("", "hint", wrap=True)
        dll.addWidget(self.message)
        lay.addWidget(dl)

        years, yl = card("Several report years",
                         "A job folder with the Weekly + Drive Test files of more than one year: every report year "
                         "is made, each from the one before it, then the screenshots one year at a time.")
        row = QHBoxLayout()
        b = QPushButton("🗓  Check a Job Folder for Years to Generate…")
        b.setObjectName("secondary")
        b.clicked.connect(self.check_years)
        row.addWidget(b)
        row.addStretch(1)
        yl.addLayout(row)
        lay.addWidget(years)

        self.results_box = QVBoxLayout()
        self.results_box.setSpacing(14)
        lay.addLayout(self.results_box)
        self.results = []
        self._shown = (None, None)
        lay.addStretch(1)
        self.refresh()

    # ---------- actions (worker thread) ----------
    def download(self):
        def go():
            download.download_from_outlook(self.job)
            self.job.show_metrics = False  # stay here: the download report is on this page
        self.run("Reading Outlook…", go)

    def check_years(self):
        job = self.job
        current = job.weekly.strip() or job.dt.strip()
        initial = os.path.dirname(current) if current else config.DOWNLOAD["jobs_root"]
        folder = QFileDialog.getExistingDirectory(self, "Select the job folder", initial)
        if not folder:
            return

        def go():
            download.check_years(job, os.path.normpath(folder))
            job.show_metrics = False
        self.run("Checking which report years can be made…", go)

    # ---------- show ----------
    def refresh(self):
        job = self.job
        text, kind = job.dl_message
        self.message.setText(text)
        self.message.setVisible(bool(text))
        set_prop(self.message, "kind", {"warn": "warn", "bad": "bad", "out": "out"}.get(kind, ""))

        for w in self.results:
            w.setParent(None)
        self.results = []
        if job.dl_report:
            self.results.append(report_card(job.dl_report))
        r = job.dl_result
        if r:
            states = {sec["state"] for sec in r["sections"]}
            kind = "problem" if r["failed"] or "fail" in states else "caution" if "warn" in states else "ok"
            self.results.append(SeverityCard(kind, "", title=r["intro"]))
            self.results += [result_section(sec) for sec in r["sections"]]
            if r["footer"]:
                foot, fl = card()
                fl.setSpacing(6)
                for k, t in r["footer"]:
                    fl.addWidget(result_line(k, t))
                self.results.append(foot)
        for w in self.results:
            self.results_box.addWidget(w)
        shown = (job.dl_report, job.dl_result)
        if self.results and (shown[0] is not self._shown[0] or shown[1] is not self._shown[1]):
            QTimer.singleShot(60, self._scroll_to_results)
        self._shown = shown

    def _scroll_to_results(self):
        if not self.results:
            return
        scroll = self.findChild(QScrollArea)
        y = self.results[0].mapTo(scroll.widget(), QPoint(0, 0)).y()
        scroll.verticalScrollBar().setValue(max(0, y - 16))
