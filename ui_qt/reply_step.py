"""
Reply step (tkinter Step 5 'Reply to the Request Email'): finds the job's request email in Outlook and opens a
Reply-All with the deliverables attached, for you to review and send. Never sends anything.
The recipients outside the allowed domains are removed by outlook_mail.open_reply_all (unchanged).
"""
import os

from PySide6.QtWidgets import QHBoxLayout, QPushButton, QVBoxLayout, QWidget

import config
import main as core

from . import job as jobs
from .widgets import SeverityCard, card, label, page_shell, pill, shadow


class ReplyPage(QWidget):
    """run(text, fn) runs the Outlook search and the reply in the worker thread."""

    def __init__(self, job: jobs.Job, run):
        super().__init__()
        self.job, self.run = job, run
        page, lay = page_shell("Reply", "Reply-All to the request email with the deliverables. The reply is "
                                        "opened for you to review - it is never sent automatically.")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(page)

        domains = config.OUTLOOK.get("allowed_reply_domains") or ["tra.gov.eg"]
        domain_txt = " / ".join("@" + d.lstrip("@") for d in domains)
        mail, ml = card("Reply to the request email (Outlook)",
                        f"Searches {core.mail_folders_text()} for the latest email whose subject matches this job "
                        f"folder's name. You review the reply and press Send yourself.")
        ml.addWidget(SeverityCard("info", f"Only {domain_txt} recipients are kept in the reply (To / CC); "
                                          f"anyone else is removed before the window opens."))
        ml.addWidget(label("Attachments", "fieldLabel"))
        self.files_box = QVBoxLayout()
        self.files_box.setSpacing(6)
        ml.addLayout(self.files_box)
        self.file_rows = []
        row = QHBoxLayout()
        self.reply_btn = QPushButton("📧  Find Request Email && Open Reply-All with Attachments")
        self.reply_btn.setObjectName("primary")
        shadow(self.reply_btn, blur=16, dy=3, alpha=50)
        self.reply_btn.clicked.connect(self.reply)
        row.addWidget(self.reply_btn)
        row.addStretch(1)
        ml.addLayout(row)
        lay.addWidget(mail)

        self.result_box = QVBoxLayout()
        lay.addLayout(self.result_box)
        self.result = None
        lay.addStretch(1)
        self.refresh()

    def reply(self):
        self.run("Searching Outlook…", lambda: jobs.reply_by_email(self.job))

    def _file_row(self, what: str, path, note_kind: str = "") -> QWidget:
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(12)
        name = label(what, "fieldLabel")
        name.setFixedWidth(190)
        h.addWidget(name)
        if path:
            h.addWidget(pill("Found", "ok"))
            v = label(os.path.basename(path), "fileName", wrap=True)
            v.setToolTip(path)
        else:
            h.addWidget(pill("Not found", note_kind or "warn"))
            v = label("—", "filePath")
        h.addWidget(v, 1)
        return w

    def refresh(self):
        job = self.job
        for w in self.file_rows:
            w.setParent(None)
        rows = []
        pv = jobs.reply_preview(job)
        if not pv:
            rows.append(label("Choose the Weekly OSS file in Files first: its folder is the job folder.", "hint",
                              wrap=True))
        elif "error" in pv:
            rows.append(label(f"Could not list the job folder: {pv['error']}", "hint", wrap=True))
        elif pv["years"]:
            ordinals = config.PREVIOUS_REPORT["ordinals"]
            rows.append(label(f"{len(pv['years'])} report years - each one is attached as its own .zip:", "hint",
                              wrap=True))
            for idx, d, found, _ in pv["years"]:
                n = sum(1 for p in found.values() if p)
                missing = [k for k, p in found.items() if not p]
                rows.append(self._file_row(f"السنة {ordinals[idx]}", f"{os.path.basename(d)}  ({n} files)"
                                           + (f"  ·  missing: {', '.join(missing)}" if missing else "")))
        else:
            for what, path in pv["files"].items():
                rows.append(self._file_row(what, path))
            for n in pv["notes"]:
                rows.append(label(f"⚠ {n}", "hint", wrap=True))
        for w in rows:
            if w.objectName() == "hint" and w.text().startswith("⚠"):
                w.setProperty("kind", "warn")
            self.files_box.addWidget(w)
        self.file_rows = rows
        self.reply_btn.setEnabled(bool(jobs.reply_folder(job)))

        if self.result is not None:
            self.result.setParent(None)
            self.result = None
        n = job.reply_notice
        if n is not None:
            self.result = SeverityCard(n.kind, n.text, title=n.title, lines=n.lines)
            self.result_box.addWidget(self.result)
