"""
Google Earth Map step (tkinter Step 4): ① the 2G points -> .txt + EDITED .kmz, opened in Google Earth Pro;
② a screenshot of the map view; and the Custom Map window (any .kmz + any sheet / metric).
"""
import os
import traceback

from PySide6.QtCore import QTimer
from PySide6.QtWidgets import QHBoxLayout, QMessageBox, QPushButton, QVBoxLayout, QWidget

import config
import google_earth
import main as core

from . import job as jobs
from . import download
from .custom_map import CustomMapDialog
from .theme import ltr
from .widgets import SeverityCard, card, label, page_shell, shadow


class GoogleEarthPage(QWidget):
    """run(text, fn) runs the export in the worker thread; on_change() refreshes the window after a screenshot."""

    def __init__(self, job: jobs.Job, run, on_change):
        super().__init__()
        self.job, self.run, self.on_change = job, run, on_change
        page, lay = page_shell("Google Earth Map", "The 2G drive test points on the job's map, then a screenshot "
                                                   "of it for the report.")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(page)

        self.prereq_box = QVBoxLayout()
        lay.addLayout(self.prereq_box)
        self.prereq = None

        export, el = card("① Export the map", "")
        self.export_text = label("", "cardSub", wrap=True)
        el.addWidget(self.export_text)
        row = QHBoxLayout()
        self.export_btn = QPushButton("①  Export .txt + build EDITED .kmz && open Google Earth")
        self.export_btn.setObjectName("primary")
        shadow(self.export_btn, blur=16, dy=3, alpha=50)
        self.export_btn.clicked.connect(self.export)
        row.addWidget(self.export_btn)
        row.addStretch(1)
        el.addLayout(row)
        lay.addWidget(export)

        self.result_box = QVBoxLayout()
        lay.addLayout(self.result_box)
        self.result = None

        shot, sl = card("② Capture the screenshot", "")
        self.shot_text = label("", "cardSub", wrap=True)
        sl.addWidget(self.shot_text)
        self.shot_state = label("", "hint", wrap=True)
        sl.addWidget(self.shot_state)
        row = QHBoxLayout()
        self.shot_btn = QPushButton("②  📷  Capture Google Earth Screenshot")
        self.shot_btn.setObjectName("primary")
        shadow(self.shot_btn, blur=16, dy=3, alpha=50)
        self.shot_btn.clicked.connect(self.capture)
        row.addWidget(self.shot_btn)
        row.addStretch(1)
        sl.addLayout(row)
        lay.addWidget(shot)

        custom, cl = card("Custom map", "Any .kmz + any Drive Test sheet and metric, coloured by value ranges, "
                                        "optionally split inside / outside a shape drawn in the .kmz.")
        row = QHBoxLayout()
        btn = QPushButton("🎨  Custom Map…")
        btn.setObjectName("secondary")
        btn.clicked.connect(self.open_custom_map)
        row.addWidget(btn)
        row.addWidget(label("Independent of the job: starts with this job's Drive Test file and .kmz when there "
                            "is one.", "hint", wrap=True), 1)
        cl.addLayout(row)
        lay.addWidget(custom)
        lay.addStretch(1)
        self.refresh()

    # ---------- ① export (worker thread) ----------
    def export(self):
        self.run("Exporting the 2G points and building the EDITED .kmz…",
                 lambda: jobs.export_google_earth(self.job))

    # ---------- ② screenshot (GUI thread, like tkinter: Google Earth must come to the front first) ----------
    def capture(self):
        job = self.job
        queued = job.capture_queue[0] if job.capture_queue else None  # multi-year: the year open in Google Earth
        if not job.dt and not queued:
            QMessageBox.warning(self, "No Drive Test File", "Please select the Drive Test Excel file first.")
            return
        hwnd = google_earth.find_google_earth_window()
        if not hwnd:
            QMessageBox.warning(self, "Google Earth Not Found", "Google Earth Pro is not open. Press ① first.")
            return
        if queued:
            out_png = queued["png"]
        else:
            out_png = jobs.screenshot_path(job, create=True)
            if os.path.exists(out_png) and QMessageBox.question(
                    self, "Overwrite?", f"Replace the existing screenshot?\n\n{out_png}") != QMessageBox.Yes:
                return
        google_earth.bring_to_front(hwnd)
        QTimer.singleShot(800, lambda: self._grab(hwnd, out_png, queued))  # time to come to the front and redraw

    def _grab(self, hwnd, out_png: str, queued=None):
        try:
            w, h = google_earth.capture_google_earth(hwnd, out_png)
        except Exception as e:
            QMessageBox.critical(self, "Screenshot Error", f"{e}\n\nDetails:\n{traceback.format_exc()}")
            return
        win = self.window()
        win.raise_()
        win.activateWindow()
        self.job.ge_notice = jobs.Notice("ok", "Screenshot saved", "",
                                         [("out", f"✓ Screenshot saved ({w}×{h}) → {out_png}")])
        self.job.status = (f"Screenshot saved: {os.path.basename(out_png)}", "ok")
        if queued:
            self.job.capture_queue.pop(0)
            download.open_next_capture(self.job, after_first=True)
        self.on_change()

    # ---------- custom map (tkinter open_custom_map) ----------
    def open_custom_map(self):
        dt = self.job.dt.strip()
        has_dt = bool(dt) and os.path.isfile(dt)
        kmz = ""
        if has_dt:
            try:
                sources = google_earth.find_source_kmz(os.path.dirname(os.path.abspath(dt)))
                kmz = sources[0] if len(sources) == 1 else ""
            except OSError:
                pass
        self.custom_map = CustomMapDialog(self.window(), excel_path=dt if has_dt else "", kmz_path=kmz)
        self.custom_map.show()

    # ---------- show ----------
    def refresh(self):
        job = self.job
        if self.prereq is not None:
            self.prereq.setParent(None)
            self.prereq = None
        no_dt = core.no_dt_mode() and job.has_weekly()
        if no_dt:
            self.prereq = SeverityCard("info", "No drive test is on: there are no points to put on the map.")
        elif not job.dt:
            self.prereq = SeverityCard("note", "Load a Drive Test file in the Files step first: the points come from "
                                               "its 2G Rx level sheet.")
        if self.prereq is not None:
            self.prereq_box.addWidget(self.prereq)
        ready = bool(job.dt) and not no_dt
        self.export_btn.setEnabled(ready)
        self.shot_btn.setEnabled(ready or bool(job.capture_queue))

        threshold = config.DT_CONFIG["thresholds"]["rx_min_dbm"]
        sheet = job.dt_sheets.get("rx_2g", "")
        self.export_text.setText(ltr(
            f"The points of the '{sheet}' sheet go into '<job> السنة X.txt' and the EDITED .kmz in the output folder "
            f"(green ≥ {threshold:g} dBm, red below), then Google Earth Pro opens it." if ready else
            "The 2G points go into a .txt and the EDITED .kmz in the output folder, then Google Earth Pro opens it."))

        png = jobs.screenshot_path(job) if ready else ""
        if job.capture_queue:  # multi-year: the year open in Google Earth
            q = job.capture_queue[0]
            self.shot_text.setText(ltr(f"Multi-year: the map of السنة {config.PREVIOUS_REPORT['ordinals'][q['idx']]} "
                                       f"is saved as {os.path.basename(os.path.dirname(q['png']))}\\"
                                       f"{os.path.basename(q['png'])}."))
            self.shot_state.setText(f"{len(job.capture_queue)} year(s) left: each ② saves one and opens the next map.")
        elif png:
            folder = os.path.basename(os.path.dirname(png))
            self.shot_text.setText(ltr(f"When the map looks good in Google Earth, the map view is saved as "
                                       f"{folder}\\{os.path.basename(png)}."))
            self.shot_state.setText("✓ A screenshot is already saved (② replaces it)." if os.path.isfile(png)
                                    else "No screenshot yet.")
        else:
            self.shot_text.setText("When the map looks good in Google Earth, the map view is saved as a .png in the "
                                   "output folder.")
            self.shot_state.setText("")

        if self.result is not None:
            self.result.setParent(None)
            self.result = None
        n = job.ge_notice
        if n is not None:
            self.result = SeverityCard(n.kind, n.text, title=n.title, lines=n.lines)
            self.result_box.addWidget(self.result)
