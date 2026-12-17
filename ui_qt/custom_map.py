"""
Custom Google Earth Map window (tkinter main.CustomMapWindow): any KMZ (optional) + any Drive Test sheet
'Time, Date, Latitude, Longitude, <metric>' -> a new .kmz with the points, optionally coloured by value ranges and
split inside / outside a shape of the KMZ, opened in Google Earth Pro.

The reading, ranges, statistics, KMZ and Excel come from main.py / google_earth.py unchanged; this is the window.
"""
import os
import re
import traceback

import pandas as pd
from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QColorDialog, QDialog, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QLabel, QLineEdit,
    QMessageBox, QPushButton, QScrollArea, QVBoxLayout, QWidget,
)

import config
import google_earth
import main as core

from .dialogs import _NoWheelCombo
from .theme import ltr
from .widgets import SeverityCard, card, label, set_prop, shadow

QUARTILES = "Quartiles of the data"


class ValueCombo(_NoWheelCombo):
    """A read-only choice list whose items are shown bidi-safe (Arabic sheet / column names) but read back raw."""

    def __init__(self, min_width: int = 0):
        super().__init__()
        self.setFocusPolicy(Qt.StrongFocus)
        if min_width:
            self.setMinimumWidth(min_width)

    def set_values(self, values, current: str = ""):
        self.blockSignals(True)
        self.clear()
        for v in values:
            self.addItem(ltr(str(v)) if v else "", v)
        self.blockSignals(False)
        self.set_value(current)

    def set_value(self, value: str):
        self.blockSignals(True)
        i = self.findData(value)
        if i < 0 and value:  # not in the list (tkinter's StringVar could hold it): keep it visible
            self.addItem(ltr(value), value)
            i = self.count() - 1
        self.setCurrentIndex(i if i >= 0 else (0 if self.count() and self.itemData(0) == "" else -1))
        self.blockSignals(False)

    def value(self) -> str:
        v = self.currentData()
        return v if isinstance(v, str) else ""


class PathEdit(QLineEdit):
    """
    A path box that reads right with Arabic folder names: while it is not being edited it shows the path with bidi
    isolates (theme.ltr), while focused the plain path. path() is always the plain path.
    """
    changed = Signal()  # the user finished editing (Enter / focus out)

    def __init__(self, path: str = "", read_only: bool = False):
        super().__init__()
        self._path = path
        self.setReadOnly(read_only)
        self._show()
        self.editingFinished.connect(self._finish)

    def path(self) -> str:
        return (self.text() if self.hasFocus() and not self.isReadOnly() else self._path).strip()

    def set_path(self, path: str):
        self._path = path
        self._show()

    def _show(self):
        self.setText(self._path if self.hasFocus() and not self.isReadOnly() else ltr(self._path))
        self.setCursorPosition(len(self.text()))  # the end (file name) shows when the path is long
        self.setToolTip(ltr(self._path))

    def _finish(self):
        if not self.isReadOnly():
            self._path = self.text().strip()
            self.changed.emit()

    def focusInEvent(self, event):
        super().focusInEvent(event)
        if not self.isReadOnly():
            self.setText(self._path)

    def focusOutEvent(self, event):
        super().focusOutEvent(event)  # emits editingFinished first
        self._show()


def _hint(text: str = "", kind: str = "") -> QLabel:
    lab = label(text, "hint", wrap=True)
    lab.setTextInteractionFlags(Qt.TextSelectableByMouse)
    if kind:
        lab.setProperty("kind", kind)
    return lab


def _say(lab: QLabel, text: str, kind: str = ""):
    """kind: '' (grey) / 'out' (green) / 'warn' (orange) / 'bad' (red), as the tkinter label colours."""
    lab.setText(ltr(text))
    set_prop(lab, "kind", kind)


def _tool(text: str, tip: str, fn) -> QPushButton:
    b = QPushButton(text)
    b.setObjectName("tool")
    b.setToolTip(tip)
    b.setCursor(Qt.PointingHandCursor)
    b.clicked.connect(lambda _=False: fn())
    return b


class CustomMapDialog(QDialog):
    def __init__(self, parent, excel_path: str = "", kmz_path: str = ""):
        super().__init__(parent)
        self.setWindowTitle("Custom Google Earth Map")
        self.setObjectName("page")
        self.setAttribute(Qt.WA_DeleteOnClose)
        screen = (parent.screen() if parent is not None else QApplication.primaryScreen()).availableGeometry()
        self.resize(min(980, screen.width() - 60), min(940, screen.height() - 60))
        self.setMinimumSize(760, 560)

        self.xls, self.df, self.records, self.dropped = None, None, [], 0
        self.event_cols = []
        self.rows = []
        self.out_edited = self.name_edited = False
        self.last_out = self.last_xlsx = None
        self.shapes, self.inside = [], None
        self._shapes_of, self._no_shape_msg = None, ""
        self._build(kmz_path)
        self._load_shapes()
        if excel_path and os.path.isfile(excel_path):
            self._load_excel(excel_path)

    # ---------- layout ----------
    def _build(self, kmz_path: str):
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.NoFrame)
        body = QWidget()
        body.setObjectName("page")
        body.setAttribute(Qt.WA_StyledBackground, True)
        lay = QVBoxLayout(body)
        lay.setContentsMargins(22, 18, 22, 12)
        lay.setSpacing(14)
        head = QVBoxLayout()
        head.setSpacing(2)
        head.addWidget(label("Custom Google Earth Map", "pageTitle"))
        head.addWidget(label("Any .kmz + any Drive Test sheet 'Time, Date, Latitude, Longitude, <metric>' → a new "
                             ".kmz with the points, opened in Google Earth Pro.", "pageSub", wrap=True))
        lay.addLayout(head)
        scroll.setWidget(body)
        outer.addWidget(scroll, 1)

        # 1. Files
        files, fl = card("1. Files")
        grid = QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(8)
        grid.setColumnStretch(1, 1)
        grid.addWidget(label("KMZ (optional)", "fieldLabel"), 0, 0)
        self.kmz_edit = PathEdit(kmz_path)
        self.kmz_edit.setPlaceholderText("Empty = a new KMZ with only the points")
        self.kmz_edit.changed.connect(self._kmz_changed)
        grid.addWidget(self.kmz_edit, 0, 1)
        kb = QHBoxLayout()
        kb.setSpacing(6)
        b = QPushButton("Browse…")
        b.setObjectName("secondary")
        b.clicked.connect(self._browse_kmz)
        kb.addWidget(b)
        kb.addWidget(_tool("✕", "No KMZ: a new KMZ with only the points",
                           lambda: (self.kmz_edit.set_path(""), self._kmz_changed())))
        grid.addLayout(kb, 0, 2)
        grid.addWidget(_hint("Empty = a new KMZ with only the points"), 1, 1)
        grid.addWidget(label("Drive Test Excel", "fieldLabel"), 2, 0)
        self.excel_edit = PathEdit(read_only=True)
        self.excel_edit.setPlaceholderText("Select the Drive Test Excel file")
        grid.addWidget(self.excel_edit, 2, 1)
        b = QPushButton("Browse…")
        b.setObjectName("secondary")
        b.clicked.connect(self._browse_excel)
        grid.addWidget(b, 2, 2, Qt.AlignLeft)
        grid.addWidget(label("Sheet", "fieldLabel"), 3, 0)
        self.sheet_cb = ValueCombo(320)
        self.sheet_cb.activated.connect(lambda _: self._load_sheet())
        grid.addWidget(self.sheet_cb, 3, 1, Qt.AlignLeft)
        fl.addLayout(grid)
        lay.addWidget(files)

        # 2. Columns
        cols, cl = card("2. Columns", "The sheet's order: Time, Date, Latitude, Longitude, metric.")
        grid = QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(4)
        self.col_cbs = {}
        for i, (key, text) in enumerate(core.POINT_FIELDS):
            lab = label(text, "fieldLabel")
            if key == "metric":
                lab.setStyleSheet("color: #0F5C7E;")
            grid.addWidget(lab, 0, i)
            cb = ValueCombo(260 if key == "metric" else 120)
            cb.activated.connect(lambda _, k=key: self._columns_changed(k))
            grid.addWidget(cb, 1, i)
            self.col_cbs[key] = cb
        grid.setColumnStretch(4, 1)
        cl.addLayout(grid)
        self.info_lbl = _hint("Select a Drive Test Excel file.")
        cl.addWidget(self.info_lbl)
        lay.addWidget(cols)

        # 3. Colours
        colors, col = card("3. Colors")
        self.color_chk = QCheckBox("Color the points by value")
        self.color_chk.setChecked(True)
        self.color_chk.toggled.connect(lambda on: self.ranges_box.setVisible(on))
        col.addWidget(self.color_chk)
        self.ranges_box = QWidget()
        rb = QVBoxLayout(self.ranges_box)
        rb.setContentsMargins(0, 0, 0, 0)
        rb.setSpacing(8)
        top = QHBoxLayout()
        top.setSpacing(10)
        top.addWidget(label("Preset", "fieldLabel"))
        self.preset_cb = ValueCombo(240)
        self.preset_cb.set_values([p["name"] for p in config.GOOGLE_EARTH.get("custom_map_presets", [])] + [QUARTILES])
        self.preset_cb.activated.connect(lambda _: self._load_preset())
        top.addWidget(self.preset_cb)
        top.addSpacing(16)
        self.legend_chk = QCheckBox("Show a legend on the map")
        self.legend_chk.setChecked(True)
        top.addWidget(self.legend_chk)
        top.addStretch(1)
        rb.addLayout(top)

        self.rows_grid = QGridLayout()
        self.rows_grid.setHorizontalSpacing(8)
        self.rows_grid.setVerticalSpacing(6)
        for c, text in enumerate(("From (≥)", "To (<)", "Color", "Points")):
            self.rows_grid.addWidget(label(text, "rangeHead"), 0, c)
        self.rows_grid.setColumnMinimumWidth(0, 120)
        self.rows_grid.setColumnMinimumWidth(1, 120)
        self.rows_grid.setColumnMinimumWidth(2, 90)
        self.rows_grid.setColumnMinimumWidth(3, 60)
        self.rows_grid.setColumnStretch(5, 1)
        rb.addLayout(self.rows_grid)
        bottom = QHBoxLayout()
        bottom.setSpacing(12)
        self.add_btn = QPushButton("+  Add range")
        self.add_btn.setObjectName("secondary")
        self.add_btn.clicked.connect(lambda: self._add_row(None, None, "#00B0F0"))
        bottom.addWidget(self.add_btn)
        self.counts_lbl = _hint()
        bottom.addWidget(self.counts_lbl, 1)
        rb.addLayout(bottom)
        rb.addWidget(_hint("Empty box = no limit. A value goes to the FIRST range it fits (top to bottom). Points "
                           "outside every range / without a value keep the plain icon."))
        col.addWidget(self.ranges_box)
        lay.addWidget(colors)

        # 4. Area
        area, al = card("4. Area - inside / outside")
        self.split_chk = QCheckBox("Split the points by a shape in the KMZ (circle / polygon):")
        self.split_chk.toggled.connect(lambda _: self._update_area())
        al.addWidget(self.split_chk)
        ind = QVBoxLayout()
        ind.setContentsMargins(25, 0, 0, 0)
        ind.setSpacing(8)
        self.area_cb = ValueCombo(560)
        self.area_cb.activated.connect(self._area_picked)
        ind.addWidget(self.area_cb, 0, Qt.AlignLeft)
        opts = QHBoxLayout()
        opts.setSpacing(20)
        self.hide_out_chk = QCheckBox("Hide the outside points on the map")
        self.xlsx_chk = QCheckBox("Save an Excel file: Summary + Inside / Outside sheets")
        self.xlsx_chk.setChecked(True)
        opts.addWidget(self.hide_out_chk)
        opts.addWidget(self.xlsx_chk)
        opts.addStretch(1)
        ind.addLayout(opts)
        self.area_lbl = _hint()
        ind.addWidget(self.area_lbl)
        al.addLayout(ind)
        lay.addWidget(area)

        # 5. Output
        out, ol = card("5. Output")
        grid = QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(8)
        grid.setColumnStretch(1, 1)
        grid.addWidget(label("Point set name", "fieldLabel"), 0, 0)
        self.name_edit = QLineEdit()
        self.name_edit.textEdited.connect(lambda _: setattr(self, "name_edited", True))
        grid.addWidget(self.name_edit, 0, 1)
        grid.addWidget(label("Save as", "fieldLabel"), 1, 0)
        self.out_edit = PathEdit()
        self.out_edit.textEdited.connect(lambda _: setattr(self, "out_edited", True))
        grid.addWidget(self.out_edit, 1, 1)
        b = QPushButton("Browse…")
        b.setObjectName("secondary")
        b.clicked.connect(self._browse_out)
        grid.addWidget(b, 1, 2)
        opts = QHBoxLayout()
        opts.setSpacing(20)
        self.txt_chk = QCheckBox("Also save the points as .txt")
        self.txt_chk.setChecked(True)
        self.hide_chk = QCheckBox("Hide the KMZ's other point sets")
        self.hide_chk.setChecked(True)
        opts.addWidget(self.txt_chk)
        opts.addWidget(self.hide_chk)
        opts.addStretch(1)
        grid.addLayout(opts, 2, 1)
        ol.addLayout(grid)
        lay.addWidget(out)

        self.result_box = QVBoxLayout()
        lay.addLayout(self.result_box)
        self.result, self.result_lines = None, []
        lay.addStretch(1)

        # buttons stay at the bottom; the sections scroll
        bar = QFrame()
        bar.setObjectName("bottomBar")
        bl = QHBoxLayout(bar)
        bl.setContentsMargins(22, 12, 22, 12)
        bl.setSpacing(10)
        self.build_btn = QPushButton("🗺  Build KMZ && Open Google Earth")
        self.build_btn.setObjectName("primary")
        shadow(self.build_btn, blur=16, dy=3, alpha=50)
        self.build_btn.clicked.connect(self.build)
        bl.addWidget(self.build_btn)
        self.shot_btn = QPushButton("📷  Capture Screenshot")
        self.shot_btn.setObjectName("secondary")
        self.shot_btn.setEnabled(False)
        self.shot_btn.clicked.connect(self.capture)
        bl.addWidget(self.shot_btn)
        self.xlsx_btn = QPushButton("📊  Open Excel")
        self.xlsx_btn.setObjectName("secondary")
        self.xlsx_btn.setEnabled(False)
        self.xlsx_btn.clicked.connect(lambda: os.startfile(self.last_xlsx))
        bl.addWidget(self.xlsx_btn)
        bl.addStretch(1)
        close = QPushButton("Close")
        close.setObjectName("ghost")
        close.clicked.connect(self.close)
        bl.addWidget(close)
        outer.addWidget(bar)

    def _show_result(self, lines: list):
        """The build's result as a card under section 5 (tkinter: the status line), scrolled into view."""
        if self.result is not None:
            self.result.setParent(None)
        self.result_lines = list(lines)
        warn = any(l.startswith("⚠") for l in lines)
        styled = [("warn" if l.startswith("⚠") else "new" if l.startswith("→") else
                   "detail" if l.startswith("   ") else "out", l) for l in lines]
        self.result = SeverityCard("caution" if warn else "ok", "", title="KMZ built", lines=styled)
        self.result_box.addWidget(self.result)
        scroll = self.findChild(QScrollArea)
        QTimer.singleShot(50, lambda: scroll.ensureWidgetVisible(self.result))

    # ---------- files / sheet / columns ----------
    def kmz(self) -> str:
        return self.kmz_edit.path()

    def excel(self) -> str:
        return self.excel_edit.path()

    def _busy(self, fn, *args):
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            return fn(*args)
        finally:
            QApplication.restoreOverrideCursor()

    def _browse_kmz(self):
        start = os.path.dirname(self.kmz() or self.excel())
        path, _ = QFileDialog.getOpenFileName(self, "Select the KMZ", start, "Google Earth KMZ (*.kmz)")
        if path:
            self.kmz_edit.set_path(os.path.normpath(path))
            self._kmz_changed()

    def _kmz_changed(self):
        self._update_defaults()
        self._busy(self._load_shapes)

    def _load_shapes(self):
        """Fills the area list from the KMZ's polygons / circles (circles and yellow shapes first)."""
        kmz = self.kmz()
        if self._shapes_of == kmz:
            return
        self._shapes_of, self.shapes = kmz, []
        error = ""
        if kmz and os.path.isfile(kmz):
            try:
                self.shapes = google_earth.list_area_shapes(kmz)
            except Exception as e:
                error = f"Could not read the shapes in the KMZ: {e}"
        labels = [s["label"] for s in self.shapes]
        self.area_cb.set_values(labels, labels[0] if labels else "")
        self.area_cb.setEnabled(bool(labels))
        self._no_shape_msg = error or ("No polygon or circle found in this KMZ." if kmz else
                                       "Select a KMZ (section 1) that has the area drawn on it.")
        self._update_area()

    def _shape(self):
        return next((s for s in self.shapes if s["label"] == self.area_cb.value()), None)

    def _area_picked(self, _=None):
        if self.split_chk.isChecked():
            self._update_area()
        else:
            self.split_chk.setChecked(True)  # toggled -> _update_area

    def _update_area(self):
        """Marks each point inside / outside the chosen shape and shows the counts and averages."""
        self.inside = None
        shape = self._shape()
        if not shape:
            _say(self.area_lbl, self._no_shape_msg, "warn" if self.split_chk.isChecked() else "")
            return
        if not self.split_chk.isChecked():
            _say(self.area_lbl, "Tick the box to split the points into inside / outside this shape.")
            return
        if not self.records:
            _say(self.area_lbl, "Select the Drive Test sheet first.")
            return
        self.inside = google_earth.points_inside(self.records, shape)
        unit = self._unit()
        ins = [p for p, i in zip(self.records, self.inside) if i]
        outs = [p for p, i in zip(self.records, self.inside) if not i]
        _say(self.area_lbl, f"{core.describe_stats('Inside', core.value_stats(ins, unit), unit)}\n"
                            f"{core.describe_stats('Outside', core.value_stats(outs, unit), unit)}",
             "out" if ins else "warn")

    def _browse_excel(self):
        start = os.path.dirname(self.excel() or self.kmz())
        path, _ = QFileDialog.getOpenFileName(self, "Select the Drive Test Excel file", start,
                                              "Excel files (*.xlsx *.xls *.xlsm)")
        if path:
            self._load_excel(os.path.normpath(path))

    def _browse_out(self):
        cur = self.out_edit.path()
        path, _ = QFileDialog.getSaveFileName(self, "Save the new KMZ as", cur, "Google Earth KMZ (*.kmz)")
        if path:
            self.out_edit.set_path(os.path.normpath(path))
            self.out_edited = True

    def _load_excel(self, path: str):
        self._busy(self._load_excel_now, path)

    def _load_excel_now(self, path: str):
        try:
            self.xls = core.excel_file(path)
            sheets = self.xls.sheet_names
        except Exception as e:
            QMessageBox.critical(self, "Excel Error", f"Could not open the file:\n{e}")
            return
        self.excel_edit.set_path(path)
        # First sheet that looks like 'Time, Date, Latitude, Longitude, <metric>'
        pick = sheets[0]
        for s in sheets:
            try:
                g = core.guess_point_columns(core.read_point_sheet(self.xls, s).head(200))
            except Exception:
                continue
            if all(k in g for k in ("lat", "lon", "metric")):
                pick = s
                break
        self.sheet_cb.set_values(sheets, pick)
        self._load_sheet_now()

    def _load_sheet(self):
        self._busy(self._load_sheet_now)

    def _load_sheet_now(self):
        try:
            self.df = core.read_point_sheet(self.xls, self.sheet_cb.value())
        except Exception as e:
            self.df = None
            QMessageBox.critical(self, "Sheet Error", f"Could not read the sheet:\n{e}")
            return
        names = [c for c in self.df.columns if not c.startswith("Unnamed")]
        guess = core.guess_point_columns(self.df)
        self.event_cols = guess.get("events", [])
        for key, _ in core.POINT_FIELDS:
            extra = [core.EVENTS_METRIC] if key == "metric" and self.event_cols else []
            self.col_cbs[key].set_values(([""] if key in ("time", "date") else []) + names + extra,
                                         guess.get(key, ""))
        self._columns_changed("metric")

    def _columns_changed(self, key):
        self._read_records()
        if key == "metric":
            preset, ranges = core.default_ranges(self.col_cbs["metric"].value(),
                                                 [p["value"] for p in core.by_event_order(self.records)])
            self.preset_cb.set_value(preset)
            self._set_rows(ranges)
            events = preset == "Events"  # one row per event: no presets / extra ranges
            self.preset_cb.setEnabled(not events)
            self.add_btn.setEnabled(not events)
        self._update_defaults()
        self._update_counts()
        self._update_area()

    def _cols(self) -> dict:
        return {k: cb.value() for k, cb in self.col_cbs.items()}

    def _read_records(self):
        self.records, self.dropped = [], 0
        cols = self._cols()
        cols["events"] = self.event_cols
        if self.df is None or not all(cols[k] for k in ("lat", "lon", "metric")):
            _say(self.info_lbl, "Choose the Latitude, Longitude and Metric columns.", "warn")
            return
        try:
            self.records, self.dropped = core.custom_point_records(self.df, cols)
        except Exception as e:
            _say(self.info_lbl, f"Could not read the columns: {e}", "bad")
            return
        vals = [p["value"] for p in self.records if p["value"] is not None]
        unit = self._unit()
        text = f"{len(self.records)} points with coordinates"
        if self.dropped:
            text += f" ({self.dropped} rows without valid coordinates skipped)"
        if cols["metric"] == core.EVENTS_METRIC:
            text += "   ·   " + core.describe_stats("Events", core.value_stats(self.records)).split(" events ", 1)[1]
            text += f"\n   from the columns: {', '.join(cols['events'])}"
        elif vals:
            text += (f"   ·   {cols['metric']}: min {min(vals):g}, average {sum(vals) / len(vals):.2f}, "
                     f"max {max(vals):g} {unit}".rstrip())
            if unit == "dBm" and "dbm" not in cols["metric"].lower():
                text += "  (dBm: every value is between -140 and -10)"
        missing = len(self.records) - len(vals)
        if missing:
            text += f"   ·   {missing} without a value"
        _say(self.info_lbl, text, "warn" if not self.records or not vals else "out")

    def _unit(self) -> str:
        """The metric's unit from its name, or 'dBm' when every value looks like a signal level."""
        return core.metric_unit(self.col_cbs["metric"].value(), [p["value"] for p in self.records])

    def _update_defaults(self):
        metric = self.col_cbs["metric"].value()
        sheet = self.sheet_cb.value()
        short = ("Events" if metric == core.EVENTS_METRIC
                 else re.sub(r"[\\/:*?\"<>|]+", "", metric).strip(" .-") or "points")
        if not self.name_edited:
            self.name_edit.setText(f"{sheet} - {short}" if sheet else short)
        if not self.out_edited:
            src = self.kmz() or self.excel()
            if src:
                stem = re.sub(r"[\s_\-]*edited\s*$", "", os.path.splitext(os.path.basename(src))[0], flags=re.I)
                self.out_edit.set_path(os.path.join(os.path.dirname(src), f"{stem} - {short[:40]}.kmz"))

    # ---------- colour ranges ----------
    def _load_preset(self):
        name = self.preset_cb.value()
        if name == QUARTILES:
            _, ranges = core.default_ranges("", [p["value"] for p in self.records], quartiles=True)
        else:
            preset = next((p for p in config.GOOGLE_EARTH.get("custom_map_presets", []) if p["name"] == name), None)
            if not preset:
                return
            ranges = [list(r) for r in preset["ranges"]]
        self._set_rows(ranges)
        self._update_counts()

    def _set_rows(self, ranges):
        for r in self.rows:
            for w in r["widgets"]:
                w.setParent(None)
        self.rows = []
        for lo, hi, color in ranges:
            self._add_row(lo, hi, color, update=False)

    def _add_row(self, lo, hi, color, update=True):
        row = {"color": color, "widgets": []}
        if isinstance(lo, str):  # an event: its name instead of From / To
            row["event"] = lo
            name = label(lo, "fieldLabel")
            row["name"] = name
            row["widgets"].append(name)
        else:
            for key, v in (("lo", lo), ("hi", hi)):
                e = QLineEdit("" if v is None else f"{v:g}")
                e.setFixedWidth(120)
                e.setPlaceholderText("no limit")
                e.textChanged.connect(lambda _: self._update_counts())
                row[key] = e
                row["widgets"].append(e)
        sw = QPushButton()
        sw.setObjectName("swatch")
        sw.setFixedWidth(90)
        sw.setCursor(Qt.PointingHandCursor)
        sw.setToolTip("Point color: click to change")
        sw.clicked.connect(lambda _=False, r=row: self._pick_color(r))
        row["btn"] = sw
        self._paint_swatch(row)
        cnt = label("", "hint")
        cnt.setMinimumWidth(60)
        row["count"] = cnt
        tools = QWidget()
        tl = QHBoxLayout(tools)
        tl.setContentsMargins(0, 0, 0, 0)
        tl.setSpacing(4)
        rm = _tool("✕", "Remove this range", lambda r=row: self._remove_row(r))
        rm.setStyleSheet("color: #C62828;")
        tl.addWidget(rm)
        tl.addWidget(_tool("▲", "Move up", lambda r=row: self._move_row(r, -1)))
        tl.addWidget(_tool("▼", "Move down", lambda r=row: self._move_row(r, 1)))
        row["widgets"] += [sw, cnt, tools]
        self.rows.append(row)
        self._place_rows()
        if update:
            self._update_counts()

    def _place_rows(self):
        for r in self.rows:  # take them out first: re-adding a widget the grid holds would add it twice
            for w in r["widgets"]:
                self.rows_grid.removeWidget(w)
        for i, r in enumerate(self.rows, start=1):
            if "event" in r:
                self.rows_grid.addWidget(r["name"], i, 0, 1, 2)
            else:
                self.rows_grid.addWidget(r["lo"], i, 0)
                self.rows_grid.addWidget(r["hi"], i, 1)
            for c, w in enumerate(r["widgets"][-3:], start=2):
                self.rows_grid.addWidget(w, i, c)

    @staticmethod
    def _paint_swatch(row):
        row["btn"].setStyleSheet(f"QPushButton#swatch {{ background: {row['color']}; }}"
                                 f"QPushButton#swatch:hover {{ border: 2px solid #0F5C7E; }}")

    def _pick_color(self, row):
        c = QColorDialog.getColor(QColor(row["color"]), self, "Point color")
        if c.isValid():
            row["color"] = c.name().upper()
            self._paint_swatch(row)

    def _remove_row(self, row):
        for w in row["widgets"]:
            w.setParent(None)
        self.rows.remove(row)
        self._place_rows()
        self._update_counts()

    def _move_row(self, row, d):
        i = self.rows.index(row)
        j = i + d
        if 0 <= j < len(self.rows):
            self.rows[i], self.rows[j] = self.rows[j], self.rows[i]
            self._place_rows()
            self._update_counts()

    @staticmethod
    def _num(text: str):
        text = text.strip().replace(",", "")
        return None if text == "" else float(text)

    def _parse_ranges(self, mark: bool = True):
        """[(lo, hi, color)] or raises ValueError naming the bad row."""
        ranges, bad = [], None
        for i, r in enumerate(self.rows, start=1):
            if "event" in r:
                ranges.append((r["event"], None, r["color"]))
                continue
            ok = True
            try:
                lo, hi = self._num(r["lo"].text()), self._num(r["hi"].text())
                if lo is not None and hi is not None and lo >= hi:
                    raise ValueError(f"Range {i}: 'From' ({lo:g}) must be smaller than 'To' ({hi:g})")
                ranges.append((lo, hi, r["color"]))
            except ValueError as e:
                ok = False
                bad = bad or (str(e) if "Range" in str(e) else f"Range {i}: not a number")
            if mark:
                for key in ("lo", "hi"):
                    set_prop(r[key], "bad", not ok)
        if bad:
            raise ValueError(bad)
        return ranges

    def _update_counts(self):
        try:
            ranges = self._parse_ranges()
        except ValueError as e:
            _say(self.counts_lbl, f"⚠ {e}", "bad")
            return
        groups, outside, no_value = core.classify_points(self.records, ranges)
        for r, g in zip(self.rows, groups):
            _say(r["count"], str(len(g)), "" if g else "warn")
        _say(self.counts_lbl, f"Outside every range: {len(outside)}   ·   No value: {len(no_value)}",
             "warn" if outside else "")

    # ---------- build / screenshot ----------
    def build(self):
        kmz, excel, out = self.kmz(), self.excel(), self.out_edit.path()
        if not excel or self.df is None:
            QMessageBox.warning(self, "No Excel", "Select the Drive Test Excel file and a sheet first.")
            return
        if not self.records:
            QMessageBox.warning(self, "No Points", "No points with valid coordinates - check the chosen columns.")
            return
        if kmz and not os.path.isfile(kmz):
            QMessageBox.warning(self, "KMZ Not Found", f"This KMZ does not exist:\n{kmz}")
            return
        if not out:
            QMessageBox.warning(self, "No Output", "Choose where to save the new KMZ.")
            return
        if not out.lower().endswith(".kmz"):
            out += ".kmz"
        if kmz and os.path.normcase(os.path.abspath(out)) == os.path.normcase(os.path.abspath(kmz)):
            QMessageBox.warning(self, "Same File", "The output must not replace the original KMZ - choose another name.")
            return
        if os.path.exists(out) and QMessageBox.question(
                self, "File Exists", f"Replace the existing file?\n\n{out}") != QMessageBox.Yes:
            return

        shape = None
        if self.split_chk.isChecked():
            shape = self._shape()
            if not shape:
                QMessageBox.warning(self, "No Area", f"{self._no_shape_msg}\n\nOr untick 'Split the points'.")
                return
            self._update_area()

        ranges = None
        if self.color_chk.isChecked():
            try:
                ranges = self._parse_ranges()
            except ValueError as e:
                QMessageBox.critical(self, "Color Ranges", str(e))
                return
            if not ranges:
                QMessageBox.warning(self, "Color Ranges", "Add at least one range, or untick 'Color the points'.")
                return

        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            lines = build_custom_map(
                kmz=kmz, excel=excel, out=out, sheet=self.sheet_cb.value(), df=self.df, records=self.records,
                cols=self._cols(), event_cols=self.event_cols, unit=self._unit(), ranges=ranges, shape=shape,
                inside=self.inside, data_name=self.name_edit.text().strip(), legend=self.legend_chk.isChecked(),
                hide_out=self.hide_out_chk.isChecked(), hide_others=self.hide_chk.isChecked(),
                save_txt=self.txt_chk.isChecked(), save_xlsx=self.xlsx_chk.isChecked())
        except PermissionError:
            QApplication.restoreOverrideCursor()
            QMessageBox.critical(self, "Could Not Save", f"Could not write:\n{out}\n\nIs it open in Google Earth? "
                                                         "Close it and try again.")
            return
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.critical(self, "KMZ Error", f"{e}\n\nDetails:\n{traceback.format_exc()}")
            return
        QApplication.restoreOverrideCursor()
        self.last_xlsx = lines.pop("xlsx")
        lines = lines["lines"]
        self.xlsx_btn.setEnabled(bool(self.last_xlsx))
        google_earth.open_in_google_earth(out)
        lines.append("→ Opening in Google Earth Pro... press 📷 when the map looks good.")
        self.last_out = out
        self.shot_btn.setEnabled(True)
        self._show_result(lines)

    def capture(self):
        if not self.last_out:
            return
        hwnd = google_earth.find_google_earth_window()
        if not hwnd:
            QMessageBox.warning(self, "Google Earth Not Found", "Google Earth Pro is not open.")
            return
        png = os.path.splitext(self.last_out)[0] + ".png"
        if os.path.exists(png) and QMessageBox.question(
                self, "Overwrite?", f"Replace the existing screenshot?\n\n{png}") != QMessageBox.Yes:
            return
        google_earth.bring_to_front(hwnd)
        QTimer.singleShot(800, lambda: self._grab(hwnd, png))

    def _grab(self, hwnd, png: str):
        try:
            w, h = google_earth.capture_google_earth(hwnd, png)
        except Exception as e:
            QMessageBox.critical(self, "Screenshot Error", f"{e}\n\nDetails:\n{traceback.format_exc()}")
            return
        self.raise_()
        self.activateWindow()
        self._show_result(self.result_lines + [f"✓ Screenshot saved ({w}×{h}) → {png}"])


def build_custom_map(*, kmz, excel, out, sheet, df, records, cols, event_cols, unit, ranges, shape, inside,
                     data_name, legend, hide_out, hide_others, save_txt, save_xlsx) -> dict:
    """
    tkinter CustomMapWindow.build after its checks, without the window: saves the ranges as last used, writes the
    .kmz (+ .txt, + the inside / outside Excel) and returns {'lines': result lines, 'xlsx': Excel path or None}.
    Raises what google_earth.build_points_kmz raises (PermissionError when the .kmz is open).
    """
    metric = cols["metric"]
    fmt_v = lambda v: "n/a" if v is None else v if isinstance(v, str) else f"{v:g} {unit}".rstrip()
    what = "Event" if metric == core.EVENTS_METRIC else metric
    where = {}
    if shape:
        where = {id(p): " | Inside" if i else " | Outside" for p, i in zip(records, inside)}
    with_desc = lambda ps: [dict(p, desc=f"{p['date']} {p['time']} | {what}: {fmt_v(p['value'])}".strip()
                                 + where.get(id(p), "")) for p in ps]
    rows = []
    if ranges:
        rows = [(color, core.range_label(lo, hi, unit)) for lo, hi, color in ranges]
        _, outside, no_value = core.classify_points(records, ranges)
        for text, ps in (("Outside the ranges", outside), ("No value", no_value)):
            if ps:
                rows.append((None, text))
        saved = core.load_user_settings().get("custom_map_ranges", {})
        keep = []
        if metric == core.EVENTS_METRIC:  # keep the colors of other sheets' events (Call Setup / HTTP End...)
            names = {r[0] for r in ranges}
            keep = [r for r in saved.get(metric, []) if isinstance(r[0], str) and r[0] not in names]
        saved[metric] = keep + [list(r) for r in ranges]
        core.save_user_setting("custom_map_ranges", saved)

    def make_groups(points):
        """One sub-folder per color range (+ outside the ranges / no value), or one plain folder."""
        if not ranges:
            return [{"label": f"{metric} ({len(points)})", "color": None, "points": with_desc(points)}]
        in_ranges, outside, no_value = core.classify_points(points, ranges)
        groups = [{"label": f"{core.range_label(lo, hi, unit)} ({len(ps)})", "color": color,
                   "points": with_desc(ps)} for (lo, hi, color), ps in zip(ranges, in_ranges)]
        for text, ps in (("Outside the ranges", outside), ("No value", no_value)):
            if ps:
                groups.append({"label": f"{text} ({len(ps)})", "color": None, "points": with_desc(ps)})
        return groups

    notes, stat_lines = [], []
    if shape:
        ins = [p for p, i in zip(records, inside) if i]
        outs = [p for p, i in zip(records, inside) if not i]
        groups = []
        for text, ps, visible in ((f"Inside {shape['name']}", ins, True), ("Outside", outs, not hide_out)):
            sub = make_groups(ps)
            g = ({"label": f"{text} ({len(ps)})", "color": None, "points": sub[0]["points"]} if not ranges
                 else {"label": f"{text} ({len(ps)})", "groups": sub})
            if not visible:
                g["visible"] = False
            groups.append(g)
        stat_lines = [core.describe_stats(lbl, core.value_stats(ps, unit), unit) for lbl, ps in
                      (("Inside", ins), ("Outside", outs), ("All", records))]
        notes = [core.describe_stats(lbl, core.value_stats(ps, unit), unit, power=False)  # legend: plain average
                 for lbl, ps in (("Inside", ins), ("Outside", outs))]
    else:
        groups = make_groups(records)
    legend_png = google_earth.make_legend_png(metric, rows, notes) if ranges and legend else None

    data_name = data_name or metric
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    res = google_earth.build_points_kmz(kmz or None, groups, out, data_name, legend_png=legend_png,
                                        hide_others=hide_others, strict=False)

    lines = [f"✓ {os.path.basename(out)}: {len(records)} points in '{data_name}'"]
    if ranges:
        lines.append("   " + "  ·  ".join(g["label"] for g in make_groups(records)))
    if shape:
        lines.append(f"✓ Area '{shape['name']}': " + "  ·  ".join(stat_lines[:2])
                     + ("  (outside points hidden on the map)" if hide_out else ""))
    if not kmz:
        lines.append("✓ New KMZ (no original KMZ was selected)")
    elif res["top_level"]:
        lines.append("⚠ The KMZ has no single main folder - the points were added at its top level")
    else:
        lines.append(f"✓ Added inside the KMZ folder '{res['main_folder']}'")
    if res["hidden"]:
        lines.append(f"✓ Other point sets hidden: {', '.join(res['hidden'])}")
    if save_txt:
        txt = os.path.splitext(out)[0] + ".txt"
        keys = [(k, cols[k]) for k, _ in core.POINT_FIELDS if cols[k]]
        field = {"time": "time", "date": "date", "lat": "lat", "lon": "lon", "metric": "value"}
        table = pd.DataFrame([{name: p[field[k]] for k, name in keys} for p in records])
        if shape:
            table["Area"] = ["Inside" if i else "Outside" for i in inside]
        table.to_csv(txt, sep="\t", index=False, encoding="utf-8")
        lines.append(f"✓ Points also saved as {os.path.basename(txt)}")
    xlsx_done = None
    if shape and save_xlsx:
        xlsx = os.path.splitext(out)[0] + " - inside-outside.xlsx"
        try:
            core.write_area_excel(xlsx, df, records, inside,
                                  {"area": f"{shape['name']} ({shape['desc']})", "excel": excel, "sheet": sheet,
                                   "metric": metric, "unit": unit, "events": event_cols}, ranges)
            xlsx_done = xlsx
            lines.append(f"✓ Excel saved → {xlsx}")
        except PermissionError:
            lines.append(f"⚠ Could not save the Excel file (is it open in Excel? close it and build again):\n   {xlsx}")
        except Exception as e:
            lines.append(f"⚠ Could not save the Excel file: {e}")
    return {"lines": lines, "xlsx": xlsx_done}
