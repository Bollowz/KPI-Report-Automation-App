# report_generator.py
import os
import io
import re
import copy
import datetime
import difflib
import json
import hashlib
import math
import shutil
import tempfile
import traceback
import tkinter as tk
from tkinter import colorchooser, filedialog, messagebox, ttk

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
from docx import Document as _DocxDocument
from docx.opc.exceptions import PackageNotFoundError
from docx.shared import Inches
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT

import config
import google_earth
import outlook_mail


def _read_shared(path: str) -> bytes:
    """Reads a file that another program (Word) holds open - with every share flag, like Explorer's copy does."""
    import win32file
    handle = win32file.CreateFile(path, win32file.GENERIC_READ,
                                  win32file.FILE_SHARE_READ | win32file.FILE_SHARE_WRITE | win32file.FILE_SHARE_DELETE,
                                  None, win32file.OPEN_EXISTING, 0, None)
    try:
        chunks = []
        while True:
            _, data = win32file.ReadFile(handle, 1 << 20)
            if not data:
                return b"".join(chunks)
            chunks.append(data)
    finally:
        handle.Close()


def Document(docx=None):
    """python-docx Document(), but a .docx that is open in Word (locked) is still read instead of failing."""
    if not isinstance(docx, str) or not os.path.isfile(docx):
        return _DocxDocument(docx)
    try:
        return _DocxDocument(docx)
    except (PermissionError, PackageNotFoundError):
        try:
            return _DocxDocument(io.BytesIO(_read_shared(docx)))
        except Exception:
            raise PermissionError(f"Could not open '{os.path.basename(docx)}' - is it open in Word?")


def excel_file(path: str) -> pd.ExcelFile:
    """pd.ExcelFile(), but a workbook that is open in Excel (locked) is still read instead of failing."""
    try:
        return pd.ExcelFile(path)
    except PermissionError:
        try:
            return pd.ExcelFile(io.BytesIO(_read_shared(path)))
        except Exception:
            raise PermissionError(f"Could not open '{os.path.basename(path)}' - is it open in Excel?")


class ReportAutomationError(Exception):
    """Custom exception to pinpoint missing files, sheets, or columns."""
    pass


# ==========================================
# INTERACTIVE COLUMN PICKER DIALOG (FALLBACK)
# ==========================================
def prompt_user_for_column(
    parent_root,
    file_label: str,
    sheet_name: str,
    metric_key: str,
    aliases_tried: list,
    available_cols: list
) -> tuple:
    """
    Opens a modal dialog allowing the user to pick the matching column from the sheet
    and optionally save that alias into config.py.
    Returns (selected_column_name, should_save_to_config) or (None, False) if cancelled.
    """
    dialog = tk.Toplevel(parent_root)
    dialog.title("Column Mapping Required")
    dialog.geometry("540x310")
    dialog.resizable(False, False)
    dialog.transient(parent_root)
    dialog.grab_set()

    result = {"col": None, "save": False}

    # Filter out blank 'Unnamed: X' columns by default for cleaner selection
    clean_cols = [c for c in available_cols if not str(c).startswith("Unnamed:")]
    display_cols = clean_cols if clean_cols else available_cols

    tk.Label(
        dialog,
        text="Could Not Automatically Match Column Header",
        font=("Segoe UI", 11, "bold"),
        fg="#B25900"
    ).pack(anchor="w", padx=16, pady=(14, 4))

    info_text = (
        f"File: {file_label}\n"
        f"Sheet: '{sheet_name}'\n"
        f"Metric Key: '{metric_key}' (Tried aliases: {aliases_tried})\n\n"
        f"Please select the correct column from this sheet:"
    )
    tk.Label(dialog, text=info_text, justify="left", font=("Segoe UI", 9)).pack(anchor="w", padx=16, pady=4)

    selected_var = tk.StringVar(value=display_cols[0] if display_cols else "")
    combo = ttk.Combobox(dialog, textvariable=selected_var, values=display_cols, width=58, state="readonly")
    combo.pack(padx=16, pady=6)

    show_all_var = tk.BooleanVar(value=False)
    def toggle_unnamed():
        combo["values"] = available_cols if show_all_var.get() else display_cols

    tk.Checkbutton(
        dialog,
        text="Show 'Unnamed' columns",
        variable=show_all_var,
        command=toggle_unnamed,
        font=("Segoe UI", 8)
    ).pack(anchor="w", padx=16)

    save_var = tk.BooleanVar(value=True)
    tk.Checkbutton(
        dialog,
        text="Remember this column name for future runs (learned_aliases.json)",
        variable=save_var,
        font=("Segoe UI", 9, "bold"),
        fg="#0F5C7E"
    ).pack(anchor="w", padx=16, pady=(6, 10))

    btn_frame = tk.Frame(dialog)
    btn_frame.pack(pady=6)

    def on_confirm():
        result["col"] = selected_var.get()
        result["save"] = save_var.get()
        dialog.destroy()

    def on_cancel():
        dialog.destroy()

    tk.Button(btn_frame, text="Confirm Selection", command=on_confirm, bg="#0F5C7E", fg="white", font=("Segoe UI", 9, "bold"), padx=14, pady=4).pack(side="left", padx=8)
    tk.Button(btn_frame, text="Cancel", command=on_cancel, padx=14, pady=4).pack(side="left", padx=8)

    parent_root.wait_window(dialog)
    return result["col"], result["save"]


# ==========================================
# REVIEW WINDOW: confirm guessed sheet / column names before generating
# ==========================================
_SECTION_LABELS = {"WEEKLY_CONFIG": "Weekly OSS", "DT_CONFIG": "Drive Test", "GOOGLE_EARTH": "Google Earth (DT)",
                   "WEEKLY_CONFIG_2G_3G": "Weekly OSS", "DT_CONFIG_2G_3G": "Drive Test",
                   "WEEKLY_CONFIG_2G_4G": "Weekly OSS", "DT_CONFIG_2G_4G": "Drive Test"}


def _guess_title(g: dict) -> str:
    if g["type"] == "sheet":
        what = "the Weekly OSS sheet" if g["section"] == "WEEKLY_CONFIG" else f"the '{g['key']}' sheet"
        return f"{_SECTION_LABELS.get(g['section'], g['section'])}: {what}"
    title = config.WEEKLY_CONFIG.get("metric_titles", {}).get(g["key"]) if g["section"] == "WEEKLY_CONFIG" else None
    label = f"'{g['key']}'" + (f" ({title})" if title else "")
    return f"{_SECTION_LABELS.get(g['section'], g['section'])}: column {label} on sheet '{g['sheet']}'"


def review_match_guesses(parent_root, guesses: list):
    """
    One window listing every guessed sheet/column. Each row has a dropdown preset to the guess:
    keep it (accept) or pick the right one. 'Save & Continue' saves them all to learned_aliases.json.
    Returns [(guess, chosen name)] or None if cancelled.
    """
    win = tk.Toplevel(parent_root)
    win.title("Confirm New Sheet / Column Names")
    win.geometry("940x560")
    win.transient(parent_root)
    win.grab_set()
    tk.Label(win, justify="left", anchor="w", font=("Segoe UI", 9), wraplength=900,
             text="These names are not in your lists yet. Check each one: keep the suggestion if it is right, "
                  "or pick the correct one from the dropdown.\nEverything you confirm is saved to "
                  "learned_aliases.json, so next time it is matched without asking.").pack(fill="x", padx=12, pady=8)

    outer = tk.Frame(win)
    outer.pack(fill="both", expand=True, padx=12)
    canvas = tk.Canvas(outer, highlightthickness=0)
    bar = tk.Scrollbar(outer, orient="vertical", command=canvas.yview)
    rows = tk.Frame(canvas)
    rows.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0, 0), window=rows, anchor="nw")
    canvas.configure(yscrollcommand=bar.set)
    canvas.pack(side="left", fill="both", expand=True)
    bar.pack(side="right", fill="y")
    # Scroll this list only ('break' keeps the main window's wheel handler from also firing)
    win.bind("<MouseWheel>", lambda e: (canvas.yview_scroll(int(-e.delta / 120), "units"), "break")[1])

    choice_vars = []
    for g in guesses:
        box = tk.Frame(rows, bd=1, relief="groove", padx=8, pady=6)
        box.pack(fill="x", pady=4)
        tk.Label(box, text=_guess_title(g), font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        known = (sheet_names_for(g["section"], g["key"]) if g["type"] == "sheet"
                 else config_alias_list(g["section"], g["key"]))
        tk.Label(box, anchor="w", justify="left", fg="#555555", font=("Segoe UI", 8), wraplength=880,
                 text=f"Your names: {', '.join(repr(n) for n in known)}\nFile(s): {', '.join(g['files'])}").pack(fill="x")
        line = tk.Frame(box)
        line.pack(fill="x", pady=(4, 0))
        if g["guess"]:
            tk.Label(line, text="Suggested →", fg="#B25900", font=("Segoe UI", 9)).pack(side="left")
        else:
            tk.Label(line, text="No match found - pick one →", fg="red", font=("Segoe UI", 9)).pack(side="left")
        var = tk.StringVar(value=g["guess"])
        cb = ttk.Combobox(line, textvariable=var, values=g["options"], state="readonly", width=70)
        cb.pack(side="left", padx=6)
        # The wheel must scroll the list, never silently change a choice
        cb.bind("<MouseWheel>", lambda e: (canvas.yview_scroll(int(-e.delta / 120), "units"), "break")[1])
        choice_vars.append(var)

    result = {"value": None}
    btns = tk.Frame(win)
    btns.pack(fill="x", padx=12, pady=8)

    def confirm():
        missing = [_guess_title(g) for g, v in zip(guesses, choice_vars) if not v.get()]
        if missing:
            messagebox.showwarning("Pick a Name", "Please pick a name for:\n\n" + "\n".join(missing), parent=win)
            return
        result["value"] = [(g, v.get()) for g, v in zip(guesses, choice_vars)]
        win.destroy()

    tk.Button(btns, text="Cancel", command=win.destroy, padx=12).pack(side="right")
    tk.Button(btns, text="Save & Continue", command=confirm, bg="#0F5C7E", fg="white",
              font=("Segoe UI", 9, "bold"), padx=12).pack(side="right", padx=8)
    parent_root.wait_window(win)
    if result["value"]:
        for g, name in result["value"]:
            learn_name("sheets" if g["type"] == "sheet" else "columns", g["section"], g["key"], name)
    return result["value"]


# ==========================================
# RESULTS WINDOW: readable summary (one colored block per year)
# ==========================================
_RESULT_STYLES = {  # kind -> (prefix, color, font[, background])
    "file":    ("📄  ", "#1A1A1A", ("Segoe UI", 11, "bold")),
    "folder":  ("       ", "#7A7A7A", ("Segoe UI", 9)),
    "mail":    ("✉  ", "#1E7B34", ("Segoe UI", 11)),
    "label":   ("", "#0F5C7E", ("Segoe UI", 11, "bold")),
    "change":  ("•  ", "#333333", ("Segoe UI", 10)),
    "ok":      ("✓  ", "#1E7B34", ("Segoe UI", 11, "bold")),
    "info":    ("ℹ  ", "#0F5C7E", ("Segoe UI", 10)),
    "warn":    ("⚠  ", "#C62828", ("Segoe UI", 11, "bold"), "#FDECEA"),
    "problem": ("⛔  ", "#FFFFFF", ("Segoe UI", 11, "bold"), "#C62828"),
    "note":    ("ℹ  ", "#6B6B6B", ("Segoe UI", 9)),
    "next":    ("➜  ", "#0F5C7E", ("Segoe UI", 11, "bold")),
}
_HEADER_COLORS = {"ok": "#0F5C7E", "warn": "#B25900", "fail": "#C62828"}


def show_results_window(parent_root, title: str, sections: list, footer: list = None, intro: str = ""):
    """
    A scrollable, colored results window.
    sections: [{title, state 'ok'|'warn'|'fail', subtitle, items: [(kind, text)]}], kinds as in _RESULT_STYLES.
    footer: [(kind, text)] shown after the sections.
    """
    win = tk.Toplevel(parent_root)
    win.title(title)
    win.geometry("940x760")
    win.minsize(600, 400)
    win.transient(parent_root)
    win.configure(bg="white")

    frame = tk.Frame(win, bg="white")
    frame.pack(fill="both", expand=True, padx=10, pady=(10, 0))
    box = tk.Text(frame, wrap="word", bg="white", relief="flat", padx=12, pady=8, cursor="arrow",
                  font=("Segoe UI", 10), spacing1=2, spacing3=2)
    bar = tk.Scrollbar(frame, command=box.yview)
    box.configure(yscrollcommand=bar.set)
    bar.pack(side="right", fill="y")
    box.pack(side="left", fill="both", expand=True)

    for state, color in _HEADER_COLORS.items():
        box.tag_configure(f"h_{state}", background=color, foreground="white", font=("Segoe UI", 12, "bold"),
                          lmargin1=8, lmargin2=8, spacing1=6, spacing3=6)
    box.tag_configure("subtitle", foreground="#6B6B6B", font=("Segoe UI", 9), lmargin1=12, lmargin2=12, spacing3=6)
    box.tag_configure("intro", font=("Segoe UI", 13, "bold"), spacing3=10)
    for kind, (_, color, font, *bg) in _RESULT_STYLES.items():
        box.tag_configure(kind, foreground=color, font=font, lmargin1=24, lmargin2=44, rmargin=12,
                          spacing1=4 if bg else 2, spacing3=4 if bg else 2, **({"background": bg[0]} if bg else {}))
    box.tag_configure("label", spacing1=10)
    box.tag_configure("gap", font=("Segoe UI", 6))
    box.tag_configure("sep", font=("Segoe UI", 2), background="#D9D9D9")

    def add_items(items):
        for kind, text in items:
            prefix = _RESULT_STYLES.get(kind, ("", None, None))[0]
            box.insert("end", prefix + text + "\n", kind if kind in _RESULT_STYLES else ())

    if intro:
        box.insert("end", intro + "\n", "intro")
    for i, sec in enumerate(sections):
        if i:
            box.insert("end", "\n", "gap")
            box.insert("end", "\n", "sep")
            box.insert("end", "\n", "gap")
        box.insert("end", sec["title"] + "\n", f"h_{sec.get('state', 'ok')}")
        if sec.get("subtitle"):
            box.insert("end", sec["subtitle"] + "\n", "subtitle")
        files = [it for it in sec["items"] if it[0] == "file"]
        others = [it for it in sec["items"] if it[0] != "file"]
        add_items(files)
        if files and others:
            box.insert("end", "\n", "gap")
        add_items(others)
    if footer:
        box.insert("end", "\n", "gap")
        box.insert("end", "\n", "sep")
        box.insert("end", "\n", "gap")
        add_items(footer)
    box.configure(state="disabled")

    btns = tk.Frame(win, bg="white")
    btns.pack(fill="x", padx=10, pady=10)
    tk.Button(btns, text="OK", command=win.destroy, width=12, bg="#0F5C7E", fg="white",
              font=("Segoe UI", 10, "bold")).pack(side="right")
    win.bind("<Return>", lambda e: win.destroy())
    win.bind("<Escape>", lambda e: win.destroy())
    win.grab_set()
    win.focus_set()
    parent_root.wait_window(win)


def file_items(path: str) -> list:
    """A saved file as result lines: its name (bold), then its folder (small, grey)."""
    return [("file", os.path.basename(path)), ("folder", os.path.dirname(path))]


_LINE_KINDS = (("⛔", "problem"), ("✗", "problem"), ("🚩", "problem"), ("⚠", "warn"), ("✓", "ok"),
               ("ℹ", "info"), ("🆕", "info"), ("✎", "change"), ("•", "change"))


def result_items(text: str) -> list:
    """Report text -> [(kind, text)] lines for show_results_window, by each line's leading symbol."""
    items = []
    for raw in (text or "").splitlines():
        line = raw.strip()
        if not line:
            continue
        kind = next((k for sym, k in _LINE_KINDS if line.startswith(sym)), None)
        if kind:
            sym = next(sym for sym, k in _LINE_KINDS if line.startswith(sym))
            items.append((kind, line[len(sym):].strip()))
        elif re.match(r"^[A-Za-z]:[\\/]", line) and os.path.splitext(line)[1]:
            items += file_items(line)
        elif line.startswith("(") and line.endswith(")"):
            items.append(("note", line[1:-1]))
        elif line.endswith(":"):
            items.append(("label", line))
        else:
            items.append(("change", line))
    return items


def items_state(items: list) -> str:
    kinds = {k for k, _ in items}
    return "fail" if "problem" in kinds else "warn" if "warn" in kinds else "ok"


# ==========================================
# RESILIENT SHEET & 4-TIER COLUMN RESOLVERS
# ==========================================
def match_default_sheet(available_sheets: list, target_name: str) -> str:
    if target_name in available_sheets:
        return target_name
    target_clean = target_name.strip().lower()
    for s in available_sheets:
        if s.strip().lower() == target_clean:
            return s
    close = difflib.get_close_matches(target_name, available_sheets, n=1, cutoff=0.6)
    if close:
        return close[0]
    return available_sheets[0] if available_sheets else ""


def _match_exact(aliases: list, cols: list):
    """Tier 1 helper: exact, then case/whitespace-insensitive. Returns (position, alias) or None."""
    for alias in aliases:
        if alias in cols:
            return cols.index(alias), alias
        alias_norm = alias.strip().lower()
        for i, c in enumerate(cols):
            if c and c.strip().lower() == alias_norm:
                return i, alias
    return None


def _match_fuzzy(aliases: list, cols: list, cutoff: float):
    """Tier 2 helper: substring LIKE '%alias%', then difflib similarity. Returns (position, alias, method) or None."""
    # Substring / SQL LIKE '%alias%'
    for alias in aliases:
        alias_norm = alias.strip().lower()
        sub_hits = [i for i, c in enumerate(cols) if c and alias_norm in c.strip().lower()]
        if sub_hits:
            return min(sub_hits, key=lambda i: len(cols[i])), alias, "LIKE"

    # difflib similarity (raw, then normalized)
    valid = [(i, c) for i, c in enumerate(cols) if c]
    raw_names = [c for _, c in valid]
    norm_names = [c.strip().lower() for _, c in valid]
    for alias in aliases:
        close = difflib.get_close_matches(alias, raw_names, n=1, cutoff=cutoff)
        if close:
            return valid[raw_names.index(close[0])][0], alias, "fuzzy"
        close = difflib.get_close_matches(alias.strip().lower(), norm_names, n=1, cutoff=cutoff)
        if close:
            return valid[norm_names.index(close[0])][0], alias, "fuzzy"
    return None


def resolve_columns(
    df: pd.DataFrame,
    required_items: dict,
    sheet_name: str,
    file_label: str,
    warnings_list: list,
    parent_root=None,
    config_section: str = "DT_CONFIG"
) -> dict:
    """
    Resolves {logical_key: single_str_or_list_of_aliases} against actual DataFrame columns:
      Tier 1:  Exact or case/whitespace-insensitive match against any alias (header row 1)
      Tier 1b: Same as Tier 1, but against header row 2 (Excel row 2 = df.iloc[0])
      Tier 2:  Substring LIKE '%alias%' then difflib fuzzy match (header row 1, logs warning)
      Tier 2b: Same as Tier 2, but against header row 2 (logs warning)
      Tier 3:  Interactive GUI column picker + optional auto-save to config.py

    NOTE: If any column is resolved from header row 2, `df` is modified IN PLACE:
    the row-2 header line is dropped from the data and columns are renamed, so
    callers can keep using the same `df` with the returned column names.
    """
    match_cfg = getattr(config, "COLUMN_MATCHING", {})
    enable_fuzzy = match_cfg.get("enable_fuzzy", True)
    cutoff = match_cfg.get("similarity_cutoff", 0.65)
    prompt_on_missing = match_cfg.get("prompt_on_missing", True)

    df.columns = [str(c) for c in df.columns]
    row1_cols = list(df.columns)
    # Excel row 2 is the first data row once pandas has consumed row 1 as the header
    row2_cols = [str(v).strip() if pd.notna(v) else "" for v in df.iloc[0]] if len(df) > 0 else []

    tag = f"[{file_label} | {sheet_name}]"
    matches = {}  # logical_key -> (header_row, column_position)

    for logical_key, alias_spec in required_items.items():
        aliases = alias_spec if isinstance(alias_spec, list) else [alias_spec]

        # Tier 1: exact on row 1
        hit = _match_exact(aliases, row1_cols)
        if hit:
            matches[logical_key] = (1, hit[0])
            continue

        # Tier 1b: exact on row 2
        hit = _match_exact(aliases, row2_cols)
        if hit:  # a known name, just in header row 2 (title row above it): nothing to report
            matches[logical_key] = (2, hit[0])
            continue

        if enable_fuzzy:
            # Tier 2: LIKE / fuzzy on row 1
            hit = _match_fuzzy(aliases, row1_cols, cutoff)
            if hit:
                matches[logical_key] = (1, hit[0])
                warnings_list.append(
                    f"{tag} '{logical_key}' matched via {hit[2]} '{hit[1]}' -> '{row1_cols[hit[0]]}'"
                )
                continue

            # Tier 2b: LIKE / fuzzy on row 2
            hit = _match_fuzzy(aliases, row2_cols, cutoff)
            if hit:
                matches[logical_key] = (2, hit[0])
                warnings_list.append(
                    f"{tag} '{logical_key}' matched via {hit[2]} '{hit[1]}' -> '{row2_cols[hit[0]]}' in header ROW 2"
                )
                continue

        # Tier 3: Interactive User Selection Popup
        if prompt_on_missing and parent_root is not None:
            chosen_col, should_save = prompt_user_for_column(
                parent_root, file_label, sheet_name, logical_key, aliases, row1_cols
            )
            if chosen_col:
                matches[logical_key] = (1, row1_cols.index(chosen_col))
                if isinstance(alias_spec, list) and chosen_col not in alias_spec:
                    alias_spec.append(chosen_col)  # this session
                saved_msg = ""
                if should_save and learn_name("columns", config_section, logical_key, chosen_col):
                    saved_msg = " (saved to learned_aliases.json)"
                warnings_list.append(
                    f"{tag} '{logical_key}' manually mapped -> '{chosen_col}'{saved_msg}"
                )
                continue

        raise ReportAutomationError(
            f"[{file_label} -> Sheet '{sheet_name}'] Could not find column for '{logical_key}' "
            f"(tried: {aliases}).\nAvailable columns found (row 1): {row1_cols}"
            f"\nAvailable columns found (row 2): {[c for c in row2_cols if c]}"
        )

    # All matched on row 1 -> nothing to restructure
    if all(row == 1 for row, _ in matches.values()):
        return {k: row1_cols[pos] for k, (_, pos) in matches.items()}

    # Header lives (at least partly) in row 2: build new column names, drop the header row from data.
    row1_positions = {pos for row, pos in matches.values() if row == 1}
    new_cols, seen = [], {}
    for i, r1 in enumerate(row1_cols):
        name = r1 if (i in row1_positions or not row2_cols[i]) else row2_cols[i]
        if name in seen:  # keep column names unique
            seen[name] += 1
            name = f"{name}.{seen[name]}"
        else:
            seen[name] = 0
        new_cols.append(name)

    df.drop(index=df.index[0], inplace=True)  # header lives in row 2 (normal for files with a title row)
    df.columns = new_cols

    return {k: new_cols[pos] for k, (_, pos) in matches.items()}


# ==========================================
# 1. CHART GENERATION ENGINE (WEEKLY OSS)
# ==========================================
def generate_weekly_charts(weekly_path: str, selected_sheet: str, warnings_list: list, parent_root=None) -> dict:
    cfg = config.WEEKLY_CONFIG
    style = config.CHART_STYLE
    file_label = os.path.basename(weekly_path)

    xls = excel_file(weekly_path)
    if selected_sheet not in xls.sheet_names:
        raise ReportAutomationError(f"[{file_label}] Selected sheet '{selected_sheet}' not found.")

    aliases_cfg = cfg.get("column_aliases", {})
    loaded = {}  # sheet -> (df, col_map)

    def load(sheet, nets):
        """The sheet with the date/network columns + the metric columns of the charts of these networks."""
        if sheet not in loaded:
            df = pd.read_excel(xls, sheet_name=sheet)
            needed_items = {"date_col": cfg["date_col"], "network_col": cfg["network_col"]}
            for col_key, _, _, net in cfg["charts"].values():
                if net in nets:
                    needed_items[col_key] = aliases_cfg.get(col_key, col_key)
            col_map = resolve_columns(df, needed_items, sheet, file_label, warnings_list, parent_root, "WEEKLY_CONFIG")
            df[col_map["date_col"]] = pd.to_datetime(df[col_map["date_col"]], errors="coerce")
            df = df.dropna(subset=[col_map["date_col"]]).sort_values(by=col_map["date_col"])
            df[col_map["network_col"]] = df[col_map["network_col"]].astype(str).str.strip()
            loaded[sheet] = (df, col_map)
        return loaded[sheet]

    def _networks_in(sheet):
        try:
            head = pd.read_excel(xls, sheet_name=sheet)
        except Exception:
            return set()
        col = next((c for c in head.columns if str(c).strip().lower() in
                    {a.strip().lower() for a in cfg["network_col"]}), None)
        return set(head[col].astype(str).str.strip()) if col is not None else set()

    # Which sheet each network's charts come from: the selected one, else its own sheet (network_sheets names,
    # then any sheet whose Network column has it)
    nets = list(dict.fromkeys(net for _, _, _, net in cfg["charts"].values()))
    in_selected = _networks_in(selected_sheet)
    sheet_of = {}
    for net in nets:
        if net in in_selected:
            sheet_of[net] = selected_sheet
            continue
        names = cfg.get("network_sheets", {}).get(net, [])
        own = _find_sheet_strict([x for x in xls.sheet_names if x != selected_sheet], names) if names else None
        if own is None or net not in _networks_in(own):
            own = next((x for x in xls.sheet_names if x != selected_sheet and net in _networks_in(x)), None)
        if own is None:
            raise ReportAutomationError(f"[{file_label}] No rows found for Network = '{net}' in sheet "
                                        f"'{selected_sheet}' or any other sheet.")
        sheet_of[net] = own
        if own.strip().lower() not in {n.strip().lower() for n in names}:
            warnings_list.append(f"[{file_label}] {net} charts read from sheet '{own}' (its Network column has {net})")

    chart_images = {}

    for tag, (metric_key, agg_func, is_pct, net_filter) in cfg["charts"].items():
        sheet = sheet_of[net_filter]
        df, col_map = load(sheet, [n for n in nets if sheet_of[n] == sheet])
        date_col, net_col = col_map["date_col"], col_map["network_col"]
        metric_col = col_map[metric_key]
        sub = df[df[net_col] == net_filter].copy()
        if sub.empty:
            raise ReportAutomationError(f"[{file_label} -> Sheet '{sheet}'] No rows found for Network = '{net_filter}'.")

        sub[metric_col] = pd.to_numeric(sub[metric_col], errors="coerce")
        grouped = (
            sub.groupby(date_col, as_index=False)[metric_col]
            .agg(agg_func)
            .sort_values(by=date_col)
        )

        x_labels = [f"{d.day}/{d.month}/{d.year}" for d in grouped[date_col]]
        y_vals = grouped[metric_col].values

        metric_pretty_name = cfg["metric_titles"].get(metric_key, metric_key)
        chart_title = f"{net_filter} - {metric_pretty_name}"

        fig, ax = plt.subplots(figsize=(style["fig_width"], style["fig_height"]), dpi=style["dpi"])
        fig.patch.set_facecolor("white")
        fig.patch.set_edgecolor(style["border_color"])
        fig.patch.set_linewidth(style["border_width"])
        ax.set_facecolor("white")

        ax.plot(
            range(len(x_labels)),
            y_vals,
            color=style["line_color"],
            linewidth=style["line_width"],
            label=net_filter
        )

        # <-- REMOVES SIDE GAPS BY LOCKING X-AXIS BOUNDS FLUSH TO EDGES -->
        ax.set_xlim(0, len(x_labels) - 1)

        ax.set_title(chart_title, color=style["title_color"], fontsize=style["title_size"], fontweight="bold", pad=14)
        ax.legend(
            loc="upper center",
            bbox_to_anchor=(0.5, -0.18),
            frameon=False,
            prop={"weight": "bold", "size": 10}
        )

        ax.set_title(chart_title, color=style["title_color"], fontsize=style["title_size"], fontweight="bold", pad=14)
        # Repositioned legend to bottom center with horizontal orientation
        ax.legend(
            loc="upper center",
            bbox_to_anchor=(0.5, -0.22),
            ncol=1,
            frameon=False,
            prop={"weight": "bold", "size": 10}
        )

        interval = style["x_tick_interval"]
        tick_positions = list(range(0, len(x_labels), interval))
        ax.set_xticks(tick_positions)
        ax.set_xticklabels(
            [x_labels[i] for i in tick_positions],
            rotation=style["x_label_rotation"],
            ha="right",
            fontweight="bold",
            fontsize=8.5,
            color="#333333"
        )
        ax.tick_params(axis="x", which="major", direction="out", length=4, color="#888888")

        ax.tick_params(axis="y", which="both", length=0)
        if is_pct:
            ax.yaxis.set_major_locator(ticker.MaxNLocator(nbins=style["y_axis_bins"]))
            ax.yaxis.set_major_formatter(ticker.FormatStrFormatter("%.2f%%"))
            ax.set_ylim(bottom=0)
        else:
            if metric_key == "Avail_Active":
                min_v = float(np.nanmin(y_vals)) if len(y_vals) > 0 else 95.0
                # 0.5% steps near 100%; a bigger round step when a bad week stretches the axis (max ~12 lines)
                step = next((st for st in (0.5, 1, 2, 2.5, 5, 10, 20)
                             if (100 - np.floor(min(95.0, min_v) / st) * st) / st <= style["y_axis_bins"]), 20)
                y_bottom = np.floor(min(95.0, min_v) / step) * step
                ax.set_ylim(bottom=y_bottom, top=100.5)
                ax.set_yticks(np.arange(y_bottom, 100.01, step))
                ax.yaxis.set_major_formatter(ticker.FormatStrFormatter("%.1f" if step < 1 else "%.0f"))
            else:
                ax.yaxis.set_major_locator(ticker.MaxNLocator(nbins=style["y_axis_bins"], integer=True))
                ax.yaxis.set_major_formatter(ticker.StrMethodFormatter("{x:,.0f}"))

        for label in ax.get_yticklabels():
            label.set_fontweight("bold")
            label.set_fontsize(9)
            label.set_color("#444444")

        ax.yaxis.grid(True, linestyle="-", linewidth=0.7, color="#D9D9D9")
        ax.xaxis.grid(False)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_visible(False)
        ax.spines["bottom"].set_color("#CCCCCC")

        plt.tight_layout()
        buf = io.BytesIO()
        plt.savefig(
            buf,
            format="png",
            dpi=style["dpi"],
            bbox_inches="tight",
            pad_inches=style["border_pad_inches"],
            facecolor=fig.get_facecolor(),
            edgecolor=fig.get_edgecolor()
        )
        plt.close(fig)
        buf.seek(0)
        chart_images[tag] = buf

    return chart_images


# ==========================================
# 2. DRIVE TEST METRICS EXTRACTION
# ==========================================
def extract_dt_metrics(dt_path: str, selected_sheets: dict, warnings_list: list, parent_root=None) -> dict:
    warnings_list += dt_date_notices(dt_path)
    if config.DT_CONFIG is config.DT_CONFIG_2G_4G:
        return extract_dt_metrics_2g4g(dt_path, selected_sheets, warnings_list, parent_root)
    return extract_dt_metrics_2g3g(dt_path, selected_sheets, warnings_list, parent_root)


def extract_dt_metrics_2g3g(dt_path: str, selected_sheets: dict, warnings_list: list, parent_root=None) -> dict:
    cfg = config.DT_CONFIG
    cols = cfg["columns"]
    thresh = cfg["thresholds"]
    file_label = os.path.basename(dt_path)

    xls = excel_file(dt_path)
    for key, s_name in selected_sheets.items():
        if s_name not in xls.sheet_names:
            raise ReportAutomationError(f"[{file_label}] Selected sheet '{s_name}' not found.")

    # --- A. CDR & CBR ---
    s_cdr = selected_sheets["cdr_cbr"]
    df_cdr = pd.read_excel(xls, sheet_name=s_cdr)
    cdr_map = resolve_columns(
        df_cdr,
        {k: cols[k] for k in ["attempt", "setup", "established", "end"]},
        s_cdr, file_label, warnings_list, parent_root, "DT_CONFIG"
    )
    attempts = int(df_cdr[cdr_map["attempt"]].notna().sum())
    setups = int(df_cdr[cdr_map["setup"]].notna().sum())
    established = int(df_cdr[cdr_map["established"]].notna().sum())
    ended = int(df_cdr[cdr_map["end"]].notna().sum())

    blocks = max(0, attempts - setups)
    drops = max(0, established - ended)
    blocks_pct = (blocks / attempts * 100.0) if attempts > 0 else 0.0
    drops_pct = (drops / established * 100.0) if established > 0 else 0.0
    warnings_list += call_red_flags(file_label, attempts, blocks, drops, established)

    # --- B. 2G Idle - received level ---
    s_rx2 = selected_sheets["rx_2g"]
    df_rx2 = pd.read_excel(xls, sheet_name=s_rx2)
    rx2_map = resolve_columns(df_rx2, {"rx_2g_val": cols["rx_2g_val"]}, s_rx2, file_label, warnings_list, parent_root, "DT_CONFIG")
    rx2_series = pd.to_numeric(df_rx2[rx2_map["rx_2g_val"]], errors="coerce").dropna()
    total_2g = int(len(rx2_series))
    bad_2g = int((rx2_series < thresh["rx_min_dbm"]).sum())
    good_2g = total_2g - bad_2g
    avg_2g = rx2_series.mean() if total_2g > 0 else 0.0

    # --- C. 3G Idle - received level ---
    s_rx3 = selected_sheets["rx_3g"]
    df_rx3 = pd.read_excel(xls, sheet_name=s_rx3)
    rx3_map = resolve_columns(df_rx3, {"rx_3g_val": cols["rx_3g_val"]}, s_rx3, file_label, warnings_list, parent_root, "DT_CONFIG")
    rx3_series = pd.to_numeric(df_rx3[rx3_map["rx_3g_val"]], errors="coerce").dropna()
    total_3g = int(len(rx3_series))
    bad_3g = int((rx3_series < thresh["rx_min_dbm"]).sum())
    good_3g = total_3g - bad_3g
    avg_3g = rx3_series.mean() if total_3g > 0 else 0.0

    # --- D. Data Export (Session Block Rate %) ---
    s_data = selected_sheets["data_exp"]
    df_data = pd.read_excel(xls, sheet_name=s_data)
    data_map = resolve_columns(
        df_data,
        {k: cols[k] for k in ["http_start", "http_end", "post_start", "post_end"]},
        s_data, file_label, warnings_list, parent_root, "DT_CONFIG"
    )
    total_starts = int(df_data[data_map["http_start"]].notna().sum() + df_data[data_map["post_start"]].notna().sum())
    total_ends = int(df_data[data_map["http_end"]].notna().sum() + df_data[data_map["post_end"]].notna().sum())
    session_blocks = max(0, total_starts - total_ends)
    session_block_pct = (session_blocks / total_starts * 100.0) if total_starts > 0 else 0.0

    # --- E. Session Setup Time ---
    s_setup = selected_sheets["setup_time"]
    df_setup = pd.read_excel(xls, sheet_name=s_setup)
    setup_map = resolve_columns(df_setup, {"setup_val": cols["setup_val"]}, s_setup, file_label, warnings_list, parent_root, "DT_CONFIG")
    setup_series = pd.to_numeric(df_setup[setup_map["setup_val"]], errors="coerce").dropna()
    avg_setup = setup_series.mean() if len(setup_series) > 0 else 0.0

    # --- F. Polqa ---
    s_polqa = selected_sheets["polqa"]
    df_polqa = pd.read_excel(xls, sheet_name=s_polqa)
    polqa_map = resolve_columns(df_polqa, {"polqa_val": cols["polqa_val"]}, s_polqa, file_label, warnings_list, parent_root, "DT_CONFIG")
    polqa_series = pd.to_numeric(df_polqa[polqa_map["polqa_val"]], errors="coerce").dropna()
    total_polqa = int(len(polqa_series))
    bad_polqa = int((polqa_series < thresh["polqa_min_mos"]).sum())
    bad_polqa_pct = (bad_polqa / total_polqa * 100.0) if total_polqa > 0 else 0.0

    calc_values = {
        "attempts": f"{attempts}",
        "blocks": f"{blocks}",
        "blocks_pct": f"{blocks_pct:.2f}%",
        "drops": f"{drops}",
        "drops_pct": f"{drops_pct:.2f}%",
        "avg_2g": f"{float(avg_2g):.2f}",
        "total_2g": f"{total_2g}",
        "bad_2g": f"{bad_2g}",
        "good_2g": f"{good_2g}",
        "avg_3g": f"{float(avg_3g):.2f}",
        "total_3g": f"{total_3g}",
        "bad_3g": f"{bad_3g}",
        "good_3g": f"{good_3g}",
        "session_block_pct": f"{session_block_pct:.2f}%",
        "avg_setup": f"{float(avg_setup):.2f}",
        "bad_polqa_pct": f"{bad_polqa_pct:.2f}%"
    }

    return {
        tag: calc_values[calc_key]
        for tag, calc_key in cfg["placeholders"].items()
    }


def _sheet_day(xls, sheet: str):
    """Most common day in a DT sheet's Date column (None if it has none)."""
    return _date_summary(_date_column(xls, sheet, config.GOOGLE_EARTH["columns"]["gps_date"]), "mode")[1]


def _sheet_days(xls, sheet: str) -> list:
    """Every different day in a sheet's Date column (text dates month-first, like Excel), sorted."""
    values = _date_column(xls, sheet, config.GOOGLE_EARTH["columns"]["gps_date"])
    if values is None:
        return []
    try:
        days = pd.to_datetime(values, errors="coerce", format="mixed").dropna().dt.normalize()
    except (ValueError, TypeError):
        return []
    return sorted(set(days))


def dt_date_notices(dt_path: str) -> list:
    """A notice when one Drive Test file holds more than one day (e.g. a sheet from another drive)."""
    try:
        xls = excel_file(dt_path)
    except Exception:
        return []
    per_sheet = {sheet: _sheet_days(xls, sheet) for sheet in xls.sheet_names}
    days = sorted({d for ds in per_sheet.values() for d in ds})
    if len(days) < 2:
        return []
    detail = "; ".join(f"'{sh}': {', '.join(_d(d) for d in ds)}" for sh, ds in per_sheet.items() if ds)
    return [f"[{os.path.basename(dt_path)}] {len(days)} different dates in this Drive Test file - {detail}. "
            f"Is a sheet from another drive? Please check"]


def _find_col(df: pd.DataFrame, aliases: list, exact: bool = False, exclude=()):
    """
    A column by its known names (exact, then close unless exact=True) without asking - None if the sheet does
    not have it. Columns in `exclude` are never returned.
    """
    pos = [i for i, c in enumerate(df.columns) if c not in exclude]
    cols = [str(df.columns[i]) for i in pos]
    cutoff = getattr(config, "COLUMN_MATCHING", {}).get("similarity_cutoff", 0.65)
    hit = _match_exact(aliases, cols) or (None if exact else _match_fuzzy(aliases, cols, cutoff))
    return df.columns[pos[hit[0]]] if hit else None


def same_call_groups(df: pd.DataFrame, seconds: float):
    """
    Rows of a call setup time sheet grouped by time: rows at most `seconds` apart are the same call.
    Returns the number of calls, or None when the sheet has no readable Time column.
    """
    col = _find_col(df, config.GOOGLE_EARTH["columns"]["gps_time"])
    if col is None:
        return None
    times = pd.to_datetime(df[col].astype(str), errors="coerce", format="mixed").dropna().sort_values()
    if times.empty:
        return None
    gaps = times.diff().dt.total_seconds().fillna(seconds + 1)
    return int((gaps > seconds).sum())


def _has_column(xls, sheet: str, aliases: list) -> bool:
    """Does the sheet have one of these columns (header row 1 or 2, exact or close)?"""
    try:
        head = pd.read_excel(xls, sheet_name=sheet, nrows=1)
    except Exception:
        return False
    row1 = [str(c) for c in head.columns]
    row2 = [str(v).strip() if pd.notna(v) else "" for v in head.iloc[0]] if len(head) else []
    cutoff = getattr(config, "COLUMN_MATCHING", {}).get("similarity_cutoff", 0.65)
    return any(_match_exact(aliases, r) or _match_fuzzy(aliases, r, cutoff) for r in (row1, row2))


def find_dt_sheet(xls, key: str, selected, col_key: str, drive_day, file_label: str, warnings_list: list) -> str:
    """
    The sheet that really holds a metric: the selected one when it has the column (and the drive test day),
    else any other sheet that does. Sheet names change, column names say what the data is
    (e.g. call setup times in a sheet named 'CST'). Data of another day (another drive) is used only if
    nothing else has the column, with a warning.
    """
    aliases = config_alias_list("DT_CONFIG", col_key)
    names = [selected] if selected in xls.sheet_names else []
    names += [s for s in xls.sheet_names if s not in names]
    other_day = []
    for sheet in names:
        if not _has_column(xls, sheet, aliases):
            continue
        day = _sheet_day(xls, sheet)
        if drive_day is not None and day is not None and day.date() != drive_day.date():
            other_day.append((sheet, day))
            continue
        if sheet != selected:
            why = (f"its dates ({_d(other_day[0][1])}) are not the drive test day ({_d(drive_day)})"
                   if other_day and other_day[0][0] == selected else f"it has no '{aliases[0]}' column")
            warnings_list.append(f"[{file_label}] {key}: used sheet '{sheet}' instead of '{selected}' - {why}")
        return sheet
    if other_day:
        sheet, day = other_day[0]
        warnings_list.append(f"[{file_label}] {key}: sheet '{sheet}' is from {_d(day)}, not the drive test day "
                             f"({_d(drive_day)}) - please check")
        return sheet
    return selected if selected in xls.sheet_names else xls.sheet_names[0]  # resolve_columns asks the user


RED_FLAG = "🚩🚩 RED FLAG"


def call_red_flags(file_label: str, attempts: int, blocks: int, drops: int, drop_base: int) -> list:
    """Big warnings when the call drop rate or call failure (block) rate is above the red_flag_pct threshold."""
    limit = config.DT_CONFIG["thresholds"].get("red_flag_pct", 10.0)
    flags = []
    for what, n, base in (("Call DROPS", drops, drop_base), ("Call FAILURES (blocks)", blocks, attempts)):
        if base and n / base * 100.0 > limit:
            flags.append(f"{RED_FLAG}: {what} {n / base * 100.0:.1f}% ({n} of {base}) - more than {limit:g}% "
                         f"[{file_label}]")
    return flags


def rfp_red_flags(file_label: str, numbers: dict, checks: list) -> list:
    """Big warnings for every RFP requirement of the results table that is not met (or could not be measured)."""
    flags = []
    for c in checks:
        v = numbers.get(c["value"])
        if v is None:
            flags.append(f"{RED_FLAG}: {c['label']} - could not be measured (no data) [{file_label}]")
            continue
        ok = {">=": v >= c["limit"], "<=": v <= c["limit"], "<": v < c["limit"], ">": v > c["limit"]}[c["op"]]
        if not ok:
            flags.append(f"{RED_FLAG}: {c['label']} - result is {v:.2f}{c.get('unit', '')} (RFP: {c['op']} "
                         f"{c['limit']:g}{c.get('unit', '')}) [{file_label}]")
    return flags


def count_call_events(df: pd.DataFrame, cols: dict) -> dict:
    """
    Calls from the event columns, row by row in time order ('attempt' needed; 'setup', 'end', 'drop' optional).
    - set up, then 'Call End' -> a good call; set up, then the next 'Call Attempt' without an end -> a drop
      (or a row in the drop column); attempt without a setup -> a block (attempts - setups).
    - No setup column: a call that ends was set up; an attempt that never ends is a failed call that can be a
      block OR a drop - counted as a block, with a notice ('unsure').
    - No end column (and no drop column): drops can't be seen - 0, with a notice.
    - A call still open when the file ends is not a drop ('open'). Events out of order are counted in 'odd'.
    Returns {attempts, setups, drops, open, unsure, odd, notes}.
    """
    has_setup, has_end = "setup" in cols, ("end" in cols or "drop" in cols)
    attempts = setups = drops = unsure = odd = 0
    state = None  # None / 'attempt' / 'setup' / 'ended'
    for _, row in df.iterrows():
        has = {k: pd.notna(row[c]) and str(row[c]).strip() != "" for k, c in cols.items()}
        if has.get("attempt"):
            if state == "setup" and has_end:
                drops += 1
            elif state == "attempt" and not has_setup:
                unsure += 1
            attempts += 1
            state = "attempt"
        if has.get("setup"):
            if state != "attempt":
                odd += 1  # setup without an attempt before it
            setups += 1
            state = "setup"
        if has.get("drop") or has.get("end"):
            if state == "attempt" and not has_setup:
                setups += 1  # it ended, so it was set up
            elif state != "setup":
                odd += 1  # end without a set-up call
            if has.get("drop"):
                drops += 1
            state = "ended"
    if state == "attempt" and not has_setup:
        unsure += 1
    notes = []
    if not has_setup:
        notes.append(f"no 'Call Setup' column - a call that ends was taken as set up; {unsure} attempt(s) that never "
                     f"ended could be blocks OR drops (counted as blocks), please check")
    if not has_end:
        notes.append("no 'Call End' column - dropped calls can't be seen (0 drops written), please check")
    if odd:
        notes.append(f"{odd} call event(s) out of order (a setup without an attempt, or an end without a "
                     f"set-up call), please check")
    if setups > attempts:
        notes.append(f"more setups ({setups}) than attempts ({attempts}), please check")
    return {"attempts": attempts, "setups": setups, "drops": drops, "open": int(state == "setup" and has_end),
            "unsure": unsure, "odd": odd, "notes": notes}


def extract_dt_metrics_2g4g(dt_path: str, selected_sheets: dict, warnings_list: list, parent_root=None) -> dict:
    """Drive test metrics of the 2G-4G template (DT_CONFIG_2G_4G). Each sheet is checked by its columns."""
    cfg = config.DT_CONFIG_2G_4G
    cols, thresh = cfg["columns"], cfg["thresholds"]
    file_label = os.path.basename(dt_path)
    xls = excel_file(dt_path)
    rx_sheet = find_dt_sheet(xls, "rx_2g", selected_sheets.get("rx_2g"), "rx_2g_val", None, file_label, warnings_list)
    drive_day = _sheet_day(xls, rx_sheet)
    used = {"rx_2g": rx_sheet}

    def series(key, col_key):
        sheet = used.get(key) or find_dt_sheet(xls, key, selected_sheets.get(key), col_key, drive_day,
                                               file_label, warnings_list)
        used[key] = sheet
        df = pd.read_excel(xls, sheet_name=sheet)
        m = resolve_columns(df, {col_key: cols[col_key]}, sheet, file_label, warnings_list, parent_root, "DT_CONFIG")
        return pd.to_numeric(df[m[col_key]], errors="coerce").dropna()

    # --- 2G Rx level ---
    rx = series("rx_2g", "rx_2g_val")
    if len(rx) and (rx > 0).any():
        warnings_list.append(f"[{file_label} | {used['rx_2g']}] {int((rx > 0).sum())} Rx level value(s) are not "
                             f"negative - please check the column")
    total_2g = int(len(rx))
    bad_2g = int((rx < thresh["rx_min_dbm"]).sum())

    # --- Calls: attempts / setups / drops ---
    cbr = find_dt_sheet(xls, "cbr", selected_sheets.get("cbr"), "attempt", drive_day, file_label, warnings_list)
    used["cbr"] = cbr
    df_cbr = pd.read_excel(xls, sheet_name=cbr)
    cbr_map = resolve_columns(df_cbr, {"attempt": cols["attempt"]}, cbr, file_label, warnings_list, parent_root,
                              "DT_CONFIG")
    # Optional event columns: count_call_events says what it could not tell. Known names only - 'Call Drop'
    # is close to 'Call End', a guessed match would count every ended call as a drop.
    for k in ("setup", "end", "drop"):
        col = _find_col(df_cbr, config_alias_list("DT_CONFIG", k), exact=True,
                        exclude=set(cbr_map.values())) if k in cols else None
        if col is not None:
            cbr_map[k] = col
    calls = count_call_events(df_cbr, cbr_map)
    warnings_list += [f"[{file_label} | {cbr}] {n}" for n in calls["notes"]]
    if calls["open"]:
        warnings_list.append(f"[{file_label} | {cbr}] the last call was set up but the file ends before its "
                             f"'Call End' - not counted as a drop")
    attempts, setups, drops = calls["attempts"], calls["setups"], calls["drops"]
    warnings_list += call_red_flags(file_label, attempts, max(0, attempts - setups), drops, setups)

    # --- POLQA, call setup time, HTTP throughput ---
    polqa = series("polqa", "polqa_val")
    setup = series("setup_time", "setup_val")
    n_calls = same_call_groups(pd.read_excel(xls, sheet_name=used["setup_time"]), thresh.get("same_call_seconds", 1.0))
    if n_calls and n_calls < len(setup):
        warnings_list.append(
            f"[{file_label} | {used['setup_time']}] {len(setup)} setup times but only {n_calls} call(s): rows "
            f"less than {thresh.get('same_call_seconds', 1.0):g} s apart belong to the same call - the % over "
            f"{thresh['setup_max_sec']:g} s is counted over all {len(setup)} rows")
    if n_calls and n_calls != setups:
        warnings_list.append(f"[{file_label}] {n_calls} call(s) in the setup time sheet '{used['setup_time']}' but "
                             f"{setups} 'Call Setup' event(s) in '{cbr}' - please check")
    method = "weibull" if thresh.get("percentile_method") == "exclusive" else "linear"

    def p10(key, col_key):
        v = series(key, col_key)
        return float(np.percentile(v, thresh["percentile"], method=method)) / thresh["kbps_per_mbps"] if len(v) else None

    pct = lambda part, whole: (part / whole * 100.0) if whole else 0.0
    numbers = {  # the results table of the template, checked against the RFP limits (rfp_checks)
        "avg_2g": float(rx.mean()) if total_2g else None,
        "setup_success_pct": pct(setups, attempts) if attempts else None,
        "drops_pct": pct(drops, setups) if setups else None,
        "bad_polqa_pct": pct(int((polqa < thresh["polqa_min_mos"]).sum()), len(polqa)) if len(polqa) else None,
        "slow_setup_pct": pct(int((setup > thresh["setup_max_sec"]).sum()), len(setup)) if len(setup) else None,
        "dl_p10": p10("http_dl", "dl_val"),
        "ul_p10": p10("http_ul", "ul_val"),
    }
    warnings_list += rfp_red_flags(file_label, numbers, cfg.get("rfp_checks", []))
    values = {
        "attempts": f"{attempts}",
        "blocks": f"{max(0, attempts - setups)}",
        "drops": f"{drops}",
        "setup_success_pct": f"{pct(setups, attempts):.2f}%",
        "drops_pct": f"{pct(drops, setups):.2f}%",
        "avg_2g": f"{float(rx.mean()) if total_2g else 0.0:.2f}",
        "total_2g": f"{total_2g}",
        "bad_2g": f"{bad_2g}",
        "good_2g": f"{total_2g - bad_2g}",
        "bad_polqa_pct": f"{pct(int((polqa < thresh['polqa_min_mos']).sum()), len(polqa)):.2f}",
        "slow_setup_pct": f"{pct(int((setup > thresh['setup_max_sec']).sum()), len(setup)):.2f}",
        "dl_p10": f"{numbers['dl_p10'] or 0.0:.2f}",
        "ul_p10": f"{numbers['ul_p10'] or 0.0:.2f}",
    }
    selected_sheets.update({k: v for k, v in used.items() if k in selected_sheets})  # show the sheets really used
    return {tag: values[key] for tag, key in cfg["placeholders"].items()}


def describe_dt_metrics(m: dict) -> str:
    """Step 3 preview of the extracted Drive Test values (2G-3G or 2G-4G placeholders)."""
    g = lambda tag: m.get("{{" + tag + "}}", "-")
    lines = [f"[{active_template()}]",
             f"• Call Attempts: {g('DT_ATTEMPTS')}   |   Blocks: {g('DT_BLOCKS')}   |   Drops: {g('DT_DROPS')} "
             f"({g('DT_DROPS_%')})",
             f"• 2G Signal Avg: {g('DT_SIGNAL_AVG_2G')} dBm (Total: {g('DT_TOTAL_SAMPLES_2G')}, "
             f"Bad < -90dBm: {g('DT_BAD_SAMPLES_2G')})"]
    if "{{DT_AUTOCALLS_%}}" in m:
        lines += [f"• Call Setup Success: {g('DT_AUTOCALLS_%')}   |   Setups > 15 s: {g('DT_SETUP_TIME_ABOVE_2_%')}%"
                  f"   |   POLQA < 1.6 MOS: {g('DT_VOICE_SAMPLES_BELOW_1.6_%')}%",
                  f"• HTTP 10th percentile: DL {g('DT_DL_10TH_PERCENTILE')} Mbps   |   UL {g('DT_UL_10TH_PERCENTILE')} Mbps"]
    else:
        lines[1] = (f"• Call Attempts: {g('DT_ATTEMPTS')}   |   Blocks: {g('DT_BLOCKS')} ({g('DT_BLOCKS_%')})   |   "
                    f"Drops: {g('DT_DROPS')} ({g('DT_DROPS_%')})")
        lines += [f"• 3G Signal Avg: {g('DT_SIGNAL_AVG_3G')} dBm (Total: {g('DT_TOTAL_SAMPLES_3G')}, "
                  f"Bad < -90dBm: {g('DT_BAD_SAMPLES_3G')})",
                  f"• Data Session Block Rate: {g('DT_SESSION_BLOCK_%')}   |   Session Setup Avg: "
                  f"{g('DT_SESSION_SETUP_TIME_AVG')}s",
                  f"• POLQA Voice Samples < 2.8 MOS: {g('DT_VOICE_SAMPLES_BELOW_2.8_%')}"]
    return "\n".join(lines)


# ==========================================
# 3. WORD DOCUMENT INJECTION
# ==========================================
def replace_in_paragraph(paragraph, text_map: dict, image_map: dict, img_width: float):
    full_text = paragraph.text
    if "{{" not in full_text:
        return

    for img_tag, img_buf in image_map.items():
        if img_tag in full_text:
            for run in paragraph.runs:
                run.text = ""
            img_buf.seek(0)
            new_run = paragraph.add_run()
            new_run.add_picture(img_buf, width=Inches(img_width))
            return

    for tag, val in text_map.items():
        if tag in paragraph.text:
            replaced_in_run = False
            for run in paragraph.runs:
                if tag in run.text:
                    run.text = run.text.replace(tag, str(val))
                    replaced_in_run = True

            if not replaced_in_run and tag in paragraph.text:
                updated_text = paragraph.text.replace(tag, str(val))
                if paragraph.runs:
                    paragraph.runs[0].text = updated_text
                    for r in paragraph.runs[1:]:
                        r.text = ""


# ==========================================
# GOOGLE EARTH: 2G DRIVE TEST POINTS EXPORT
# ==========================================
def _fmt_date(v) -> str:
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return ""
    if isinstance(v, (datetime.datetime, datetime.date, pd.Timestamp)):
        return f"{v.day}/{v.month}/{v.year}"  # Day first
    return str(v).strip()


def _fmt_time(v) -> str:
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return ""
    if isinstance(v, (datetime.datetime, datetime.time, pd.Timestamp)):
        return v.strftime("%H:%M:%S")
    return str(v).strip()


def extract_2g_points(dt_path: str, sheet_name: str, warnings_list: list, parent_root=None) -> pd.DataFrame:
    """
    Reads Time, Date, Latitude, Longitude and RxLev from the DT 2G sheet (same 3-tier column matching).
    Returns a clean DataFrame (rows without valid coordinates removed), keeping the original column names.
    """
    file_label = os.path.basename(dt_path)
    df = pd.read_excel(excel_file(dt_path), sheet_name=sheet_name)
    items = dict(config.GOOGLE_EARTH["columns"])
    items["rx_2g_val"] = config.DT_CONFIG["columns"]["rx_2g_val"]
    cmap = resolve_columns(df, items, sheet_name, file_label, warnings_list, parent_root, "GOOGLE_EARTH")

    lat = pd.to_numeric(df[cmap["gps_lat"]], errors="coerce")
    lon = pd.to_numeric(df[cmap["gps_lon"]], errors="coerce")
    out = pd.DataFrame({
        cmap["gps_time"]: df[cmap["gps_time"]].map(_fmt_time),
        cmap["gps_date"]: df[cmap["gps_date"]].map(_fmt_date),
        cmap["gps_lat"]: lat,
        cmap["gps_lon"]: lon,
        cmap["rx_2g_val"]: pd.to_numeric(df[cmap["rx_2g_val"]], errors="coerce").round(2),
    })
    valid = lat.between(-90, 90) & lon.between(-180, 180) & ~((lat == 0) & (lon == 0))
    out = out[valid].reset_index(drop=True)
    if out.empty:
        raise ReportAutomationError(f"[{file_label} -> Sheet '{sheet_name}'] No rows with valid Latitude/Longitude found.")
    out.attrs["colmap"] = cmap
    return out


def detect_drive_test_year(points_df: pd.DataFrame):
    """
    Year of the drive test, read from the Date column (normally a single day).
    Returns (year_str_or_None, note_or_None).
    """
    dates = points_df[points_df.attrs["colmap"]["gps_date"]].astype(str)
    years = dates.str.extract(r"\b((?:19|20)\d{2})\b", expand=False).dropna()
    if years.empty:
        return None, "No year found in the Date column - year not added to the .txt name."
    counts = years.value_counts()
    year = counts.index[0]
    if len(counts) > 1:
        found = ", ".join(f"{y} ({n} rows)" for y, n in counts.items())
        return year, f"Date column has several years: {found} - used {year}."
    return year, None


def strip_ordinal_phrase(name: str) -> str:
    """'قرية الطرفة (السنة الثالثة)' -> 'قرية الطرفة' (removes the year ordinal and its 'السنة' word / brackets)."""
    hit = find_ordinal(name)
    if not hit:
        return name.strip()
    (s, e), _, _ = hit
    m = re.search(rf"[\(\[\-–_\s]*(?:[{ARABIC_CHARS}]*سن[ةه]\s+)?$", name[:s])
    start = m.start() if m else s
    rest = re.sub(r"^\s*[\)\]]", "", name[e:])
    return (name[:start] + rest).strip(" -_–")


def txt_export_name(folder_name: str, year, ordinal_idx=None) -> str:
    """
    Name of the drive-test point set: '<folder name> السنة الثانية.txt' when the report year is known
    (two years' drive tests can fall in the same calendar year), else '<folder name> <year>.txt'.
    """
    if ordinal_idx is not None:
        return f"{strip_ordinal_phrase(folder_name)} السنة {config.PREVIOUS_REPORT['ordinals'][ordinal_idx]}.txt"
    if year and not folder_name.strip().endswith(year):
        return f"{folder_name} {year}.txt"
    return f"{folder_name}.txt"


def points_to_records(points_df: pd.DataFrame) -> list:
    cmap = points_df.attrs["colmap"]
    return [
        {"lat": float(r[cmap["gps_lat"]]), "lon": float(r[cmap["gps_lon"]]),
         "rx": None if pd.isna(r[cmap["rx_2g_val"]]) else float(r[cmap["rx_2g_val"]]),
         "time": r[cmap["gps_time"]], "date": r[cmap["gps_date"]]}
        for _, r in points_df.iterrows()
    ]


# ==========================================
# CUSTOM MAP (Step 4 window): any KMZ + any sheet 'Time, Date, Latitude, Longitude, <metric>'
# ==========================================
POINT_FIELDS = [("time", "Time"), ("date", "Date"), ("lat", "Latitude"), ("lon", "Longitude"), ("metric", "Metric")]


EVENTS_METRIC = "★ Combined events"  # the metric choice that merges one-event-per-row text columns


def read_point_sheet(path, sheet: str) -> pd.DataFrame:
    """
    The sheet with its header row (row 1, or row 2 when row 1 is mostly empty). Column names are strings.
    path: a file path (read even if open in Excel) or an open pd.ExcelFile.
    """
    xls = excel_file(path) if isinstance(path, str) else path
    df = pd.read_excel(xls, sheet_name=sheet)
    named = [c for c in df.columns if not str(c).startswith("Unnamed")]
    if len(named) < 2 and len(df) > 1:
        df = pd.read_excel(xls, sheet_name=sheet, header=1)
    df.columns = [str(c) for c in df.columns]
    return df


def find_event_columns(df: pd.DataFrame, exclude=()) -> list:
    """
    Text columns that each mark an event, one event per row - e.g. 'Call Attempt, Call Setup, Call Established,
    Call End' or 'HTTP Start, HTTP End, HTTP Uplink Start, HTTP Uplink End'. [] if the sheet is not like that.
    """
    cand = []
    for c in df.columns:
        if c in exclude or c.startswith("Unnamed"):
            continue
        filled = df[c].dropna()
        filled = filled[filled.astype(str).str.strip() != ""]
        if len(filled) and pd.to_numeric(filled, errors="coerce").notna().mean() < 0.5:
            cand.append(c)
    if len(cand) < 2:
        return []
    filled = df[cand].notna() & (df[cand].astype(str).apply(lambda s: s.str.strip()) != "")
    per_row = filled.sum(axis=1)
    rows = int((per_row > 0).sum())
    return cand if rows and (per_row > 1).sum() <= 0.02 * rows else []


def combined_events(df: pd.DataFrame, event_cols: list) -> pd.Series:
    """One text column from the event columns: the filled cell's text (its column name if the cell is a number)."""
    def pick(row):
        for c in event_cols:
            v = row[c]
            if pd.notna(v) and str(v).strip():
                return c if pd.api.types.is_number(v) else str(v).strip()
        return None
    return df[event_cols].apply(pick, axis=1)


def looks_like_dbm(values) -> bool:
    """All numbers between -140 and -10: a signal level (RxLev / RSCP / RSRP) even without '(dBm)' in the name."""
    vals = [v for v in values if isinstance(v, (int, float)) and not isinstance(v, bool)]
    return len(vals) >= 5 and all(-140 <= v <= -10 for v in vals)


def guess_point_columns(df: pd.DataFrame) -> dict:
    """
    {time, date, lat, lon, metric: column name} - by name (Step 4 aliases), else by position
    (the sheets are 'Time, Date, Latitude, Longitude, <metric>'). Metric = the 5th column when it holds numbers,
    else the combined event columns (+ 'events': [...]), else the first other mostly-numeric column.
    """
    cols = [c for c in df.columns if not c.startswith("Unnamed")]
    aliases = config.GOOGLE_EARTH["columns"]
    out, used = {}, set()
    for i, (key, alias_key) in enumerate((("time", "gps_time"), ("date", "gps_date"), ("lat", "gps_lat"),
                                          ("lon", "gps_lon"))):
        free = [c for c in cols if c not in used]
        hit = _match_exact(aliases[alias_key], free)
        name = free[hit[0]] if hit else (cols[i] if i < len(cols) and cols[i] not in used else None)
        if name:
            out[key] = name
            used.add(name)
    rest = [c for c in cols if c not in used]
    numeric = [c for c in rest if pd.to_numeric(df[c], errors="coerce").notna().mean() > 0.5]
    events = find_event_columns(df, used)
    if len(cols) > 4 and cols[4] in rest and (cols[4] in numeric or not events):
        out["metric"] = cols[4]
    elif events:
        out["metric"], out["events"] = EVENTS_METRIC, events
    elif numeric:
        out["metric"] = numeric[0]
    if events:
        out["events"] = events
    return out


def metric_unit(metric: str, values=None) -> str:
    """
    'RxLevSub (dBm) - .Server' -> 'dBm', 'Call_Setup_Time_sec' -> 'sec'; no unit in the name but every value
    between -140 and -10 -> 'dBm' (a signal level); else ''.
    """
    if metric == EVENTS_METRIC:
        return ""
    m = re.search(r"\(([^()]{1,12})\)", metric)
    if m:
        return m.group(1).strip()
    m = re.search(r"[_\s](sec|ms|dbm|kbps|mbps|%)$", metric, re.IGNORECASE)
    if m:
        return m.group(1)
    return "dBm" if values is not None and looks_like_dbm(values) else ""


def custom_point_records(df: pd.DataFrame, cols: dict) -> tuple:
    """
    Points with valid coordinates: [{lat, lon, time, date, value}] (value None if not a number; the event
    text for the combined event columns, cols['events']), plus the number of rows dropped for bad coordinates.
    """
    lat = pd.to_numeric(df[cols["lat"]], errors="coerce")
    lon = pd.to_numeric(df[cols["lon"]], errors="coerce")
    rank = pd.Series(0, index=df.index)
    if cols["metric"] == EVENTS_METRIC:
        event_cols = cols.get("events") or []
        val = combined_events(df, event_cols)
        if event_cols:  # the event's column position: lists the events in the sheet's column order
            rank = pd.Series(df[event_cols].notna().to_numpy().argmax(axis=1), index=df.index)
    else:
        val = pd.to_numeric(df[cols["metric"]], errors="coerce")
    valid = lat.between(-90, 90) & lon.between(-180, 180) & ~((lat == 0) & (lon == 0))
    times = df[cols["time"]].map(_fmt_time) if cols.get("time") else pd.Series("", index=df.index)
    dates = df[cols["date"]].map(_fmt_date) if cols.get("date") else pd.Series("", index=df.index)
    records = [{"lat": float(lat[i]), "lon": float(lon[i]), "time": times[i], "date": dates[i],
                "value": None if val[i] is None or (not isinstance(val[i], str) and pd.isna(val[i]))
                else (val[i] if isinstance(val[i], str) else float(val[i])), "row": i, "rank": int(rank[i])}
               for i in df.index[valid]]
    return records, int((~valid).sum())


def by_event_order(points: list) -> list:
    """The points sorted by their event's column (stable): events then list in the sheet's column order."""
    return sorted(points, key=lambda p: p.get("rank", 0))


EVENT_COLORS = ["#0070C0", "#FFC000", "#00B050", "#FF0000", "#7030A0", "#00B0F0", "#FF66CC", "#996633"]


def value_stats(points: list, unit: str = "") -> dict:
    """{points, with_value, avg, power_avg (dBm only: mean of mW, back to dBm), min, max} - None if no value."""
    vals = [p["value"] for p in points if isinstance(p["value"], (int, float))]
    out = {"points": len(points), "with_value": len(vals), "avg": None, "power_avg": None, "min": None, "max": None,
           "events": {}}
    for p in by_event_order(points):
        if isinstance(p["value"], str):
            out["events"][p["value"]] = out["events"].get(p["value"], 0) + 1
    if vals:
        out.update(avg=sum(vals) / len(vals), min=min(vals), max=max(vals))
        if unit.lower() == "dbm":
            out["power_avg"] = 10 * math.log10(sum(10 ** (v / 10) for v in vals) / len(vals))
    return out


def describe_stats(label: str, st: dict, unit: str = "", power: bool = True) -> str:
    """'Inside: 162 points, average -71.40 dBm (power average -69.80)' / 'Inside: 102 events (Call Setup 25, ...)'."""
    if st.get("events"):
        return f"{label}: {st['points']} events (" + ", ".join(f"{k} {n}" for k, n in st["events"].items()) + ")"
    text = f"{label}: {st['points']} points"
    if st["avg"] is not None:
        text += f", average {st['avg']:.2f} {unit}".rstrip()
        if power and st["power_avg"] is not None:
            text += f" (power average {st['power_avg']:.2f})"
    elif st["points"]:
        text += ", no values"
    return text


def write_area_excel(path: str, df: pd.DataFrame, records: list, inside: list, info: dict,
                     ranges=None) -> None:
    """
    '<name> - inside-outside.xlsx': Summary, All points (the sheet's columns + 'Area'), Inside, Outside.
    info: {area, excel, sheet, metric, unit, events (event columns, for the combined events)}.
    ranges: [(lo, hi, color)] (or [(event, None, color)]) for a count per range / event, or None.
    """
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    unit = info["unit"]
    data = df[[c for c in df.columns if not (c.startswith("Unnamed") and df[c].isna().all())]].copy()
    area = pd.Series("No coordinates", index=data.index, dtype=object)
    for p, ins in zip(records, inside):
        area[p["row"]] = "Inside" if ins else "Outside"
    categorical = info["metric"] == EVENTS_METRIC
    if categorical:
        data.insert(len(data.columns), "Event", combined_events(df, info.get("events") or []))
    data.insert(len(data.columns), "Area", area)
    groups = [("Inside", [p for p, i in zip(records, inside) if i]),
              ("Outside", [p for p, i in zip(records, inside) if not i]), ("All points", records)]

    metric_text = (f"Combined events: {', '.join(info.get('events') or [])}" if categorical else info["metric"])
    summary = [["Area", info["area"]], ["Drive Test file", os.path.basename(info["excel"])],
               ["Sheet", info["sheet"]], ["Metric", metric_text], []]
    if categorical:
        summary.append(["Group", "Events"])
    else:
        summary.append(["Group", "Points", "With a value", f"Average {unit}".strip(), "Min", "Max"]
                       + (["Power average (dBm)"] if unit.lower() == "dbm" else []))
    header_rows = [6]
    for label, ps in groups:
        st = value_stats(ps, unit)
        rnd = lambda v: None if v is None else round(v, 2)
        if categorical:
            summary.append([label, st["points"]])
            continue
        summary.append([label, st["points"], st["with_value"], rnd(st["avg"]), rnd(st["min"]), rnd(st["max"])]
                       + ([rnd(st["power_avg"])] if unit.lower() == "dbm" else []))
    if ranges:
        summary += [[], ["Event" if categorical else "Range", "Inside", "Inside %", "Outside", "Outside %",
                         "All", "All %"]]
        header_rows.append(len(summary))
        split = [classify_points(ps, ranges)[0] for _, ps in groups]
        for k, (lo, hi, _) in enumerate(ranges):
            row = [range_label(lo, hi, unit)]
            for (_, ps), g in zip(groups, split):
                with_val = sum(1 for p in ps if p["value"] is not None)
                row += [len(g[k]), round(100 * len(g[k]) / with_val, 1) if with_val else None]
            summary.append(row)

    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        pd.DataFrame(summary).to_excel(xw, sheet_name="Summary", header=False, index=False)
        data.to_excel(xw, sheet_name="All points", index=False)
        data[data["Area"] == "Inside"].to_excel(xw, sheet_name="Inside", index=False)
        data[data["Area"] == "Outside"].to_excel(xw, sheet_name="Outside", index=False)
        bold, fill = Font(bold=True), PatternFill("solid", fgColor="DDEBF7")
        for ws in xw.book.worksheets:
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(width + 2, 10), 60)
            if ws.title == "Summary":
                for r in range(1, 5):
                    ws.cell(r, 1).font = bold
                for r in header_rows:
                    for c in ws[r]:
                        if c.value is not None:
                            c.font, c.fill = bold, fill
                ws.cell(7, 1).fill = PatternFill("solid", fgColor="E2EFDA")
            else:
                ws.freeze_panes = "A2"
                for c in ws[1]:
                    c.font, c.fill = bold, fill
                    c.alignment = Alignment(horizontal="center")


def range_label(lo, hi, unit: str = "") -> str:
    """'≥ -75 dBm', '-85 to -75 dBm', '< -100 dBm', 'All values'; an event name (text) as it is."""
    if isinstance(lo, str):
        return lo
    u = f" {unit}" if unit else ""
    if lo is not None and hi is not None:
        return f"{lo:g} to {hi:g}{u}"
    if lo is not None:
        return f"≥ {lo:g}{u}"
    if hi is not None:
        return f"< {hi:g}{u}"
    return "All values"


def classify_points(records: list, ranges: list) -> tuple:
    """
    ranges: [(lo or None, hi or None, color)] - a value belongs to the FIRST range with lo <= value < hi.
    An event range is (event name, None, color): the value must be that name.
    Returns (one point list per range, points outside every range, points without a value).
    """
    groups, outside, no_value = [[] for _ in ranges], [], []
    for p in records:
        v = p["value"]
        if v is None:
            no_value.append(p)
            continue
        for i, (lo, hi, _) in enumerate(ranges):
            if isinstance(lo, str) or isinstance(v, str):
                if v == lo:
                    groups[i].append(p)
                    break
            elif (lo is None or v >= lo) and (hi is None or v < hi):
                groups[i].append(p)
                break
        else:
            outside.append(p)
    return groups, outside, no_value


def default_ranges(metric: str, values: list, quartiles: bool = False) -> tuple:
    """
    (preset name, [[lo, hi, color]]) for a metric: last used ones, else a config preset (a dBm preset also when
    the values look like dBm), else quartiles. Events: one row per event name, last used colors kept.
    """
    saved = load_user_settings().get("custom_map_ranges", {}).get(metric)
    if metric == EVENTS_METRIC or any(isinstance(v, str) for v in values):
        cats = list(dict.fromkeys(v for v in values if isinstance(v, str)))
        old = {r[0]: r[2] for r in (saved or []) if isinstance(r[0], str)}
        return "Events", [[c, None, old.get(c, EVENT_COLORS[i % len(EVENT_COLORS)])] for i, c in enumerate(cats)]
    if saved and not quartiles:
        return "Last used", [list(r) for r in saved]
    low = metric.lower() + (" dbm" if looks_like_dbm(values) else "")
    for preset in ([] if quartiles else config.GOOGLE_EARTH.get("custom_map_presets", [])):
        if any(k in low for k in preset["keywords"]):
            return preset["name"], [list(r) for r in preset["ranges"]]
    vals = sorted(v for v in values if v is not None)
    if len(vals) < 4:
        return "", [[None, None, "#00B050"]]
    q = [round(vals[int(len(vals) * f)], 2) for f in (0.25, 0.5, 0.75)]
    return "Quartiles of the data", [[None, q[0], "#FF0000"], [q[0], q[1], "#FFC000"],
                                     [q[1], q[2], "#92D050"], [q[2], None, "#00B050"]]


# ==========================================
# USER SETTINGS (remembered between sessions)
# ==========================================
SETTINGS_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "user_settings.json")


def load_user_settings() -> dict:
    try:
        with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_user_setting(key: str, value) -> None:
    settings = load_user_settings()
    settings[key] = value
    try:
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(settings, f, indent=2)
    except OSError:
        pass  # Non-critical: app still works, path just won't be remembered


# ==========================================
# LEARNED SHEET / COLUMN NAMES (confirmed by the user, merged on top of config.py)
# ==========================================
# learned_aliases.json: {"columns": {"DT_CONFIG": {"setup_val": ["..."]}}, "sheets": {"DT_CONFIG": {"setup_time": ["..."]}}}
LEARNED_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "learned_aliases.json")


def _load_learned() -> dict:
    try:
        with open(LEARNED_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        return {}
    if not isinstance(data, dict):
        return {}
    for kind in ("sheets", "columns"):  # names learned before the 2G-4G type existed belong to 2G-3G
        part = data.get(kind, {})
        for old, new in (("DT_CONFIG", "DT_CONFIG_2G_3G"), ("WEEKLY_CONFIG", "WEEKLY_CONFIG_2G_3G")):
            if old in part:
                merged = part.setdefault(new, {})
                for key, names in part.pop(old).items():
                    merged.setdefault(key, [])
                    merged[key] += [n for n in names if n not in merged[key]]
    return data


# ---------- Report type: 2G-3G or 2G-4G (each has its own WEEKLY_CONFIG_* / DT_CONFIG_* in config.py) ----------
_ACTIVE_TEMPLATE = {"name": config.TEMPLATE_DEFAULT}


def active_template() -> str:
    return _ACTIVE_TEMPLATE["name"]


def set_template(name: str) -> bool:
    """Makes config.WEEKLY_CONFIG / config.DT_CONFIG point to the report type's own sections. True if it changed."""
    if name not in config.TEMPLATES:
        name = config.TEMPLATE_DEFAULT
    t = config.TEMPLATES[name]
    changed = name != _ACTIVE_TEMPLATE["name"]
    _ACTIVE_TEMPLATE["name"] = name
    config.WEEKLY_CONFIG = getattr(config, t["weekly"])
    config.DT_CONFIG = getattr(config, t["dt"])
    return changed


def real_section(section: str) -> str:
    """'DT_CONFIG' / 'WEEKLY_CONFIG' -> the active report type's own section name (e.g. 'DT_CONFIG_2G_4G')."""
    t = config.TEMPLATES[active_template()]
    return {"WEEKLY_CONFIG": t["weekly"], "DT_CONFIG": t["dt"]}.get(section, section)


def _is_weekly(section: str) -> bool:
    return section.startswith("WEEKLY_CONFIG")


def dt_sheet_columns(cfg=None) -> dict:
    """{DT sheet key: [column keys on it]} of the active (or given) DT settings."""
    return (cfg or config.DT_CONFIG)["sheet_columns"]


set_template(config.TEMPLATE_DEFAULT)


def _column_section(section: str, key: str) -> str:
    """The Google Earth export also reads the DT 'rx_2g_val' column, which lives in DT_CONFIG."""
    if section == "GOOGLE_EARTH" and key not in config.GOOGLE_EARTH["columns"]:
        return "DT_CONFIG"
    return section


def config_alias_list(section: str, key: str) -> list:
    """The (live) list of known column names in config for a column key. Single strings become lists."""
    section = real_section(_column_section(section, key))
    cfg = getattr(config, section)
    if _is_weekly(section):
        holder = cfg if key in ("date_col", "network_col") else cfg.setdefault("column_aliases", {})
        holder.setdefault(key, [key])
    else:
        holder = cfg["columns"]
    if not isinstance(holder[key], list):
        holder[key] = [holder[key]]
    return holder[key]


def sheet_names_for(section: str, key: str) -> list:
    """Known names of a sheet: the config.py name, then the learned ones."""
    section = real_section(section)
    cfg = getattr(config, section)
    base = cfg["sheet_name"] if _is_weekly(section) else cfg["sheets"][key]
    learned = _load_learned().get("sheets", {}).get(section, {}).get(key, [])
    return [base] + [n for n in learned if n != base]


def _apply_learned_columns():
    for section, keys in _load_learned().get("columns", {}).items():
        for key, names in keys.items():
            try:
                lst = config_alias_list(section, key)
            except (AttributeError, KeyError):
                continue
            lst += [n for n in names if n not in lst]


def learn_name(kind: str, section: str, key: str, name: str) -> bool:
    """Saves a confirmed sheet/column name (kind 'sheets' or 'columns') to learned_aliases.json + memory."""
    section = real_section(_column_section(section, key) if kind == "columns" else section)
    data = _load_learned()
    names = data.setdefault(kind, {}).setdefault(section, {}).setdefault(key, [])
    if name not in names:
        names.append(name)
    if kind == "columns":
        lst = config_alias_list(section, key)
        if name not in lst:
            lst.append(name)
    try:
        with open(LEARNED_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        return True
    except OSError:
        return False


_apply_learned_columns()


def _sheet_known(sheet: str, names: list) -> bool:
    return sheet.strip().lower() in {n.strip().lower() for n in names}


def match_sheet(available: list, section: str, key: str):
    """Returns (sheet, exact): a known (config / learned) name, else the closest guess."""
    names = sheet_names_for(section, key)
    for n in names:
        for s in available:
            if s.strip().lower() == n.strip().lower():
                return s, True
    return match_default_sheet(available, names[0]), False


# Columns checked on each sheet: (sheet section, sheet key) -> [(column section, column key)]
def _weekly_column_keys() -> list:
    cfg = config.WEEKLY_CONFIG
    keys = ["date_col", "network_col"] + [k for k, _, _, _ in cfg["charts"].values()]
    return [("WEEKLY_CONFIG", k) for k in dict.fromkeys(keys)]


def match_checks(weekly=None, weekly_sheet=None, dt=None, dt_sheets=None, metrics=True, ge=True) -> list:
    """
    Builds the list of sheets/columns to check: [(path, sheet section, sheet key, sheet or None, [(sec, key)])].
    Sheet None = picked automatically (match_sheet).
    """
    checks = []
    if weekly:
        checks.append((weekly, "WEEKLY_CONFIG", "sheet_name", weekly_sheet, _weekly_column_keys()))
    if dt:
        for key, col_keys in dt_sheet_columns().items():
            cols = [("DT_CONFIG", c) for c in col_keys] if metrics else []
            if key == "rx_2g" and ge:
                cols += [("GOOGLE_EARTH", c) for c in config.GOOGLE_EARTH["columns"]]
                if not metrics:
                    cols.append(("DT_CONFIG", "rx_2g_val"))
            if cols:
                checks.append((dt, "DT_CONFIG", key, (dt_sheets or {}).get(key), cols))
    return checks


def find_match_guesses(checks: list) -> list:
    """
    Reads only the header rows (1 and 2) and returns every sheet/column that is NOT a known name:
    [{type: 'sheet'|'column', section, key, sheet_key, files, sheet, guess, options}]. Same guesses are grouped.
    """
    match_cfg = getattr(config, "COLUMN_MATCHING", {})
    enable_fuzzy = match_cfg.get("enable_fuzzy", True)
    cutoff = match_cfg.get("similarity_cutoff", 0.65)
    groups = {}

    def add(kind, section, key, sheet_key, path, sheet, guess, options):
        g = groups.setdefault((kind, section, key, guess), {
            "type": kind, "section": section, "key": key, "sheet_key": sheet_key, "files": [],
            "sheet": sheet, "guess": guess, "options": []})
        if os.path.basename(path) not in g["files"]:
            g["files"].append(os.path.basename(path))
        g["options"] += [o for o in options if o not in g["options"]]

    books = {}
    for path, s_section, s_key, sheet, col_keys in checks:
        try:
            xls = books.get(path) or books.setdefault(path, excel_file(path))
        except Exception:
            continue
        if sheet is None:
            sheet, exact = match_sheet(xls.sheet_names, s_section, s_key)
        else:
            exact = _sheet_known(sheet, sheet_names_for(s_section, s_key))
        if not exact:
            add("sheet", s_section, s_key, s_key, path, sheet, sheet, xls.sheet_names)
        try:
            head = pd.read_excel(xls, sheet_name=sheet, nrows=1)
        except Exception:
            continue
        row1 = [str(c) for c in head.columns]
        row2 = [str(v).strip() if pd.notna(v) else "" for v in head.iloc[0]] if len(head) else []
        named1 = [c for c in row1 if c.strip() and not c.startswith("Unnamed:")]
        # Row 1 is just a title (one cell, the rest 'Unnamed')? Then the real header is row 2; else row 2 is data.
        options = list(dict.fromkeys(named1 if len(named1) > 1 else named1 + [c for c in row2 if c]))
        for c_section, c_key in col_keys:
            aliases = config_alias_list(c_section, c_key)
            if _match_exact(aliases, row1) or _match_exact(aliases, row2):
                continue
            guess = ""
            if enable_fuzzy:
                hit1 = _match_fuzzy(aliases, row1, cutoff)
                hit = hit1 or _match_fuzzy(aliases, row2, cutoff)
                if hit:
                    guess = (row1 if hit1 else row2)[hit[0]]
            add("column", c_section, c_key, s_key, path, sheet, guess, options)
    return list(groups.values())


# ==========================================
# DRIVE TEST FILE AUTO-DETECTION & OUTPUT NAMING
# ==========================================
# Which DT column keys live on which DT sheet (mirrors extract_dt_metrics)
DT_MIN_SHEET_RATIO = 0.6    # >= 60% of expected DT sheets must be found
DT_MIN_COLUMN_RATIO = 0.6   # >= 60% of expected DT columns must be found in those sheets


def _find_sheet_strict(available_sheets: list, target_name: str):
    """Like match_default_sheet, but returns None instead of falling back to the first sheet.
    target_name can be a list of known names (config + learned): exact matches on any of them come first."""
    names = target_name if isinstance(target_name, list) else [target_name]
    for n in names:
        for s in available_sheets:
            if s.strip().lower() == n.strip().lower():
                return s
    target_norm = names[0].strip().lower()
    norm_map = {s.strip().lower(): s for s in available_sheets}
    close = difflib.get_close_matches(target_norm, list(norm_map.keys()), n=1, cutoff=0.75)
    return norm_map[close[0]] if close else None


def dt_template_of(path: str):
    """(report type, score) of the DT layout an Excel file matches best ((None, 0) when none)."""
    scores = {name: score_dt_candidate(path, name) for name in config.TEMPLATES}
    best = max(scores, key=scores.get)
    return (best, scores[best]) if scores[best] > 0 else (None, 0.0)


def score_dt_candidate(path: str, template=None) -> float:
    """
    Silently checks whether an Excel file looks like a Drive Test report
    (sheet names + header names in row 1 or 2). Returns a 0..1 score, or 0 if it fails the thresholds.
    template None = the best score of every report type's DT layout.
    """
    if template is None:
        return max(score_dt_candidate(path, name) for name in config.TEMPLATES)
    section = config.TEMPLATES[template]["dt"]
    cfg = getattr(config, section)
    try:
        xls = excel_file(path)
    except Exception:
        return 0.0

    found_sheets = {}
    for key in cfg["sheets"]:
        s = _find_sheet_strict(xls.sheet_names, sheet_names_for(section, key))
        if s:
            found_sheets[key] = s
    sheet_ratio = len(found_sheets) / len(cfg["sheets"])
    if sheet_ratio < DT_MIN_SHEET_RATIO:
        return 0.0

    total_cols, found_cols = 0, 0
    for key, col_keys in dt_sheet_columns(cfg).items():
        total_cols += len(col_keys)
        if key not in found_sheets:
            continue
        try:
            head = pd.read_excel(xls, sheet_name=found_sheets[key], nrows=1)
        except Exception:
            continue
        headers = [str(c).strip().lower() for c in head.columns]
        if len(head) > 0:  # header row 2 candidates
            headers += [str(v).strip().lower() for v in head.iloc[0] if pd.notna(v)]
        for ck in col_keys:
            spec = cfg["columns"][ck]
            aliases = spec if isinstance(spec, list) else [spec]
            if any(a.strip().lower() in h for a in aliases for h in headers if h):
                found_cols += 1
    col_ratio = found_cols / total_cols if total_cols else 0.0
    if col_ratio < DT_MIN_COLUMN_RATIO:
        return 0.0
    return (sheet_ratio + col_ratio) / 2.0


def find_dt_file_near(weekly_path: str):
    """Looks for the Drive Test Excel file in the same folder as the Weekly file. Returns (path, n_candidates)."""
    folder = os.path.dirname(os.path.abspath(weekly_path))
    weekly_abs = os.path.normcase(os.path.abspath(weekly_path))
    candidates = [
        os.path.join(folder, f) for f in os.listdir(folder)
        if f.lower().endswith((".xlsx", ".xls"))
        and not f.startswith("~$")  # Excel lock/temp files
        and os.path.normcase(os.path.join(folder, f)) != weekly_abs
    ]
    best_path, best_score = None, 0.0
    for c in candidates:
        score = score_dt_candidate(c)
        if score > best_score:
            best_path, best_score = c, score
    return best_path, len(candidates)


ARABIC_CHARS = r"؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿"
ARABIC_RUN_RE = re.compile(rf"[{ARABIC_CHARS}]+(?:[\s_\-]+[{ARABIC_CHARS}]+)*")


def extract_arabic_name(file_path: str) -> str:
    """Returns the Arabic text found in a file's name (joined with spaces), or '' if none."""
    stem = os.path.splitext(os.path.basename(file_path))[0]
    parts = [re.sub(r"[\s_\-]+", " ", m).strip() for m in ARABIC_RUN_RE.findall(stem)]
    return " ".join(p for p in parts if p)


def output_dir(job_folder: str, create: bool = False, ordinal_idx=None) -> str:
    """
    The sub-folder of the job folder where every generated file is saved: 'Edited', or with the report's
    year ordinal 'Edited - السنة الثالثة' (ordinal_idx = index in PREVIOUS_REPORT 'ordinals').
    """
    name = config.OUTPUT["subfolder"]
    if ordinal_idx is not None:
        fmt = config.OUTPUT.get("ordinal_folder_format", "{subfolder} - السنة {ordinal}")
        name = fmt.format(subfolder=name, ordinal=config.PREVIOUS_REPORT["ordinals"][ordinal_idx])
    path = os.path.join(job_folder, name)
    if create:
        os.makedirs(path, exist_ok=True)
    return path


def output_dirs(job_folder: str) -> list:
    """Existing output sub-folders of a job folder ('Edited', 'Edited - السنة ...'), newest first."""
    base = normalize_arabic(config.OUTPUT["subfolder"])
    try:
        dirs = [os.path.join(job_folder, d) for d in os.listdir(job_folder)
                if os.path.isdir(os.path.join(job_folder, d)) and normalize_arabic(d).startswith(base)]
    except OSError:
        return []
    return sorted(dirs, key=os.path.getmtime, reverse=True)


def _ensure_parent(path: str):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)


def build_output_path(word_path: str, dt_path: str) -> str:
    """
    Output = '<template name>_<Arabic name from DT file>.docx', or '<template name>_<YYYY-MM-DD>.docx',
    saved in the job folder's 'Edited' sub-folder (the DT file's folder; the Weekly file when there is no DT).
    """
    base_dir = output_dir(os.path.dirname(os.path.abspath(dt_path)))
    base_name = re.sub(r"_no_kpi$", "", os.path.splitext(os.path.basename(word_path))[0], flags=re.IGNORECASE)
    suffix = extract_arabic_name(dt_path) or datetime.date.today().strftime("%Y-%m-%d")
    return os.path.join(base_dir, with_edited_tag(f"{base_name}_{suffix}") + ".docx")


OUTPUT_TAG = "_EDITED"


def with_edited_tag(stem: str) -> str:
    """Appends '_EDITED' to a file name (without extension), unless it already ends with it (e.g. '__EDITED')."""
    if re.search(r"_*edited\s*$", stem, re.IGNORECASE):
        return stem
    return stem + OUTPUT_TAG


# ==========================================
# PREVIOUS YEAR REPORT: DETECTION, NAMING & MERGE
# ==========================================
def normalize_arabic(text: str) -> str:
    """Normalizes Arabic spelling variants so e.g. الأولى / الاولي / الأولي and الثانية / الثانيه compare equal."""
    text = re.sub("[ً-ٰٟـ]", "", text)        # diacritics (tashkeel) + tatweel
    text = re.sub("[أإآٱ]", "ا", text)  # أ إ آ ٱ -> ا
    text = text.replace("ى", "ي")                      # ى -> ي
    text = text.replace("ة", "ه")                      # ة -> ه
    text = text.replace("ؤ", "و")                      # ؤ -> و
    text = text.replace("ئ", "ي")                      # ئ -> ي
    text = re.sub(r"[\s_\-\.]+", " ", text)
    return text.strip().lower()


def name_matches_keyword(file_name: str, keyword: str, cutoff: float) -> bool:
    """Arabic-normalized substring match, falling back to fuzzy matching over word windows."""
    name = normalize_arabic(os.path.splitext(file_name)[0])
    key = normalize_arabic(keyword)
    if key in name:
        return True
    words, n = name.split(), len(key.split())
    for size in (n, n + 1, max(1, n - 1)):  # allow one extra/missing word
        for i in range(len(words) - size + 1):
            if difflib.SequenceMatcher(None, " ".join(words[i:i + size]), key).ratio() >= cutoff:
                return True
    return False


def _strip_al(word_norm: str) -> str:
    """Removes the definite article 'ال' from a normalized word (الاولي -> اولي)."""
    return word_norm[2:] if word_norm.startswith("ال") and len(word_norm) > 3 else word_norm


def find_ordinal(stem: str):
    """
    Finds the year ordinal in a file name, with or without 'ال' and with any spelling variant:
    الأولى / الاولي / أولي / سنة أولي, الثانية / الثانيه / ثانية ...
    Returns (span, index, has_al) or None. Prefers the word right after 'سنة' / 'السنة'.
    """
    ordinal_cores = [_strip_al(normalize_arabic(o)) for o in config.PREVIOUS_REPORT["ordinals"]]
    year_words = {"سنه", "السنه"}  # سنه / السنه (normalized)
    hits, prev_word = [], ""
    for m in re.finditer(rf"[{ARABIC_CHARS}]+", stem):
        w = normalize_arabic(m.group())
        core = _strip_al(w)
        if core in ordinal_cores:
            hits.append((prev_word in year_words, m.span(), ordinal_cores.index(core), core != w))
        prev_word = w
    if not hits:
        return None
    after_year = [h for h in hits if h[0]]
    _, span, idx, has_al = (after_year or hits)[-1]
    return span, idx, has_al


def _target_ordinal(idx: int, target_idx=None):
    """The ordinal index to write: the manually chosen one, or the next one (None if past the last)."""
    if target_idx is not None:
        return target_idx
    return idx + 1 if idx + 1 < len(config.PREVIOUS_REPORT["ordinals"]) else None


def next_report_path(prev_path: str, target_idx=None):
    """
    Same name as the previous report with the ordinal bumped (الأولى -> الثانية ...), or set to target_idx.
    If no ordinal (or already the last one), appends today's date instead. Returns (path, note_or_None).
    """
    job_folder = os.path.dirname(os.path.abspath(prev_path))
    if normalize_arabic(os.path.basename(job_folder)).startswith(normalize_arabic(config.OUTPUT["subfolder"])):
        job_folder = os.path.dirname(job_folder)  # source is last year's output: new year folder goes NEXT to it
    stem, ext = os.path.splitext(os.path.basename(prev_path))
    ordinals = config.PREVIOUS_REPORT["ordinals"]
    hit = find_ordinal(stem)
    new_idx = _target_ordinal(hit[1], target_idx) if hit else None
    if hit and new_idx is not None:
        (s, e), idx, has_al = hit
        new_word = ordinals[new_idx]
        if not has_al:  # keep the original style: 'سنة أولي' -> 'سنة ثانية' (no 'ال')
            new_word = new_word[2:]
        new_stem = with_edited_tag(stem[:s] + new_word + stem[e:])
        name_hit = find_ordinal(new_stem)  # the output folder is named after the NEW file name's ordinal
        folder = output_dir(job_folder, ordinal_idx=name_hit[1] if name_hit else None)
        return os.path.join(folder, new_stem + ext), None
    if not hit:  # no year in the name: use the one written inside the file (or go-live), add the new year to the name
        text_idx, how = report_ordinal(prev_path)
        new_idx = _target_ordinal(text_idx, target_idx) if text_idx is not None else None
        if new_idx is not None:
            clean = re.sub(r"[\s_\-]*edited\s*$", "", stem, flags=re.IGNORECASE).rstrip()
            word = f"(السنة {ordinals[new_idx]})"
            if how == "golive":  # 'تقرير نهائي ... (انشاء)' -> 'تقرير نهائي ... (السنة الأولى)'
                names = "|".join(_flex_regex(w) for w in config.FINAL_REPORT["golive"]["name_words"])
                renamed, n = re.subn(rf"\(?\s*(?<![{ARABIC_CHARS}])(?:{names})(?![{ARABIC_CHARS}])\s*\)?",
                                     word, clean, count=1)
                new_stem = with_edited_tag(renamed if n else f"{clean} {word}")
                note = (f"First-year job (no year yet, went live) → {word} "
                        f"{'replaced the construction word' if n else 'added'} in the new name")
            else:
                new_stem = with_edited_tag(f"{clean} {word}")
                note = (f"No year in the file name - used the one inside it ({ordinals[text_idx]}) and added "
                        f"'{word}' to the new name")
            return os.path.join(output_dir(job_folder, ordinal_idx=new_idx), new_stem + ext), note
    today = datetime.date.today().strftime("%Y-%m-%d")
    note = ("Last supported ordinal reached" if hit else "No year ordinal (الأولى, الثانية, ...) found in the name")
    return (os.path.join(output_dir(job_folder), with_edited_tag(f"{stem}_{today}") + ext),
            f"{note} - today's date was added instead.")


def _ordinal_index(word: str):
    cores = [_strip_al(normalize_arabic(o)) for o in config.PREVIOUS_REPORT["ordinals"]]
    core = _strip_al(normalize_arabic(word))
    return cores.index(core) if core in cores else None


def check_report_ordinal(path: str) -> tuple:
    """
    Safety check on a generated report: the year ordinal in its FILE NAME must equal every year ordinal
    INSIDE its text (السنة الثالثة ...) and the ordinal of the folder it is saved in.
    Returns (problems, notes) - problems = real mismatches, notes = things that could not be checked.
    """
    ordinals = config.PREVIOUS_REPORT["ordinals"]
    name = os.path.basename(path)
    problems, notes = [], []
    name_hit = find_ordinal(os.path.splitext(name)[0])
    name_idx = name_hit[1] if name_hit else None
    folder_hit = find_ordinal(os.path.basename(os.path.dirname(path)))
    folder_idx = folder_hit[1] if folder_hit else None
    if name_idx is None:
        notes.append(f"{name}: no year ordinal in the file name - nothing to check")
        if folder_idx is not None:
            problems.append(f"{name}: saved in folder '{os.path.basename(os.path.dirname(path))}' "
                            f"but its name has no year ordinal")
        return problems, notes
    if folder_idx is not None and folder_idx != name_idx:
        problems.append(f"{name}: file name says {ordinals[name_idx]} but the folder says {ordinals[folder_idx]}")
    try:
        year_hits = [h for h in find_text_ordinals(Document(path)) if h["is_year"]]
    except Exception as e:
        notes.append(f"{name}: could not read the text to check the year ({e})")
        return problems, notes
    wrong = [h for h in year_hits if _ordinal_index(h["old"]) != name_idx]
    for h in wrong:
        problems.append(f"{name}: file name says {ordinals[name_idx]} but the text says «{h['context']}»")
    if not year_hits:
        notes.append(f"{name}: no 'السنة ...' found inside the text - only the file name was checked")
    return problems, notes


def secure_report_folder(path: str) -> tuple:
    """
    Runs check_report_ordinal on a saved report. If it fails while the report sits in a year-named folder
    ('Edited - السنة ...'), the report is moved to the plain 'Edited' folder (and the year folder removed if
    left empty), so a year-named folder never holds a report of another year.
    Returns (final_path, problems, notes).
    """
    problems, notes = check_report_ordinal(path)
    folder = os.path.dirname(path)
    if problems and find_ordinal(os.path.basename(folder)):
        dest = os.path.join(output_dir(os.path.dirname(folder), create=True), os.path.basename(path))
        os.replace(path, dest)
        try:
            os.rmdir(folder)  # only succeeds if nothing else is in it
        except OSError:
            pass
        problems.append(f"→ moved to '{os.path.basename(os.path.dirname(dest))}' instead: {dest}")
        return dest, problems, notes
    return path, problems, notes


def describe_ordinal_check(problems: list, notes: list) -> str:
    if problems:
        return "⛔ YEAR CHECK FAILED:\n" + "\n".join(f"• {p}" for p in problems)
    return "✓ Year check passed (file name = text = folder)" + "".join(f"\n  ({n})" for n in notes)


# Normalized forms of 'year' (سنة / السنة / للسنة / لسنة / بالسنة / بسنة) - an ordinal right after one is a year ordinal
YEAR_WORDS_NORM = {"سنه", "السنه", "للسنه",
                   "لسنه", "بالسنه", "بسنه"}


def _own_text_nodes(p_elm):
    """w:t nodes belonging to this paragraph only (not to a text box paragraph nested inside it)."""
    return [t for t in p_elm.iter(qn("w:t")) if next(t.iterancestors(qn("w:p")), None) is p_elm]


def _replace_span(t_nodes, start: int, end: int, new_text: str):
    """Replaces characters [start, end) of the paragraph text, even when the word is split over several runs."""
    pos, placed = 0, False
    for t in t_nodes:
        txt = t.text or ""
        s, e = pos, pos + len(txt)
        pos = e
        if e <= start or s >= end:
            continue
        a, b = max(start, s) - s, min(end, e) - s
        t.text = txt[:a] + ("" if placed else new_text) + txt[b:]
        t.set(qn("xml:space"), "preserve")
        placed = True


def _text_containers(doc, stop_after=None):
    """Body elements (up to and including stop_after) + every header/footer of the document."""
    for el in doc.element.body.iterchildren():
        yield el
        if el is stop_after:
            break
    seen = set()
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer, s.even_page_header, s.even_page_footer):
            if not hf.is_linked_to_previous and id(hf._element) not in seen:
                seen.add(id(hf._element))
                yield hf._element


def find_text_ordinals(doc, stop_after=None, target_idx=None) -> list:
    """
    Scans the report text (Arabic-normalized) for ordinal words.
    Year ordinals become the next one, or ordinals[target_idx] when chosen manually.
    Returns one dict per hit: old, new (None if not changeable), context, is_year, and the info to replace it.
    """
    ordinals = config.PREVIOUS_REPORT["ordinals"]
    cores = [_strip_al(normalize_arabic(o)) for o in ordinals]
    hits = []
    for container in _text_containers(doc, stop_after):
        for p in container.iter(qn("w:p")):
            t_nodes = _own_text_nodes(p)
            text = "".join(t.text or "" for t in t_nodes)
            words = list(re.finditer(rf"[{ARABIC_CHARS}]+", text))
            for i, m in enumerate(words):
                norm = normalize_arabic(m.group())
                core = _strip_al(norm)
                if core not in cores:
                    continue
                idx, has_al = cores.index(core), core != norm
                is_year = i > 0 and normalize_arabic(words[i - 1].group()) in YEAR_WORDS_NORM
                new = None
                new_idx = _target_ordinal(idx, target_idx) if is_year else None
                if new_idx is not None and new_idx != idx:
                    new = ordinals[new_idx] if has_al else ordinals[new_idx][2:]
                hits.append({
                    "p": p, "t_nodes": t_nodes, "start": m.start(), "end": m.end(),
                    "old": m.group(), "new": new, "is_year": is_year,
                    "context": " ".join(w.group() for w in words[max(0, i - 3): i + 1]),
                })
    return hits


def apply_text_ordinals(hits: list) -> list:
    """Replaces every changeable year ordinal found by find_text_ordinals. Returns 'old -> new' descriptions."""
    changes = []
    # Replace from the end of each paragraph backwards so earlier offsets stay valid
    for h in sorted(hits, key=lambda h: (id(h["p"]), -h["start"])):
        if h["new"]:
            _replace_span(h["t_nodes"], h["start"], h["end"], h["new"])
            changes.append(f"«{h['context']}» : {h['old']} → {h['new']}")
    return changes


def describe_text_ordinals(hits: list) -> list:
    """Human-readable lines for the in-app notice."""
    lines = []
    for h in hits:
        if h["new"]:
            lines.append(f"«{h['context']}» : {h['old']} → {h['new']}")
        elif h["is_year"]:
            lines.append(f"«{h['context']}» : already the chosen year / last supported ordinal - left unchanged")
        else:
            lines.append(f"«{h['context']}» : not after 'سنة' - left unchanged, please check")
    return lines


def _phrase_regex(phrase: str):
    words = re.findall(r"\w+", phrase)
    return re.compile(r"[\W_]+".join(map(re.escape, words)) + r"\.?", re.IGNORECASE)


def _para_text(p_elm) -> str:
    return "".join(t.text or "" for t in p_elm.iter(qn("w:t")))


def _anchor_regex():
    """The anchor phrase, optionally followed by ', 2G & 4G short & long calls' (3G or 4G, & or 'and')."""
    cfg = config.PREVIOUS_REPORT
    rx = r"[\W_]+".join(map(re.escape, re.findall(r"\w+", cfg["anchor_phrase"])))
    tail = cfg.get("anchor_tail")
    if tail:
        parts = [r"(?:&|and)" if w == "&" else r"[34]G" if re.fullmatch(r"[34]G", w) else re.escape(w)
                 for w in re.findall(r"\w+|&", tail)]
        rx += r"(?:[\s,;:\-]+" + r"\s*".join(parts) + ")?"
    return re.compile(rx + r"\.?", re.IGNORECASE)


_WORD_RX = lambda w: re.compile(rf"(?<![0-9A-Za-z]){re.escape(w)}(?![0-9A-Za-z])")


def replace_template_words(doc, stop_after=None) -> list:
    """
    The active report type's 'replace_words' (2G-4G: '3G' -> '4G') in the report text, up to the paragraph
    stop_after (the anchor; what follows is replaced by the template anyway). Returns the changes.
    """
    t = config.TEMPLATES[active_template()]
    words = t.get("replace_words", {})
    changes = []
    fix = t.get("covered_by")
    if fix:  # 'The area is covered by 1 site (2G)' -> '... (2G – 4G)' (the number of sites is kept)
        rx = re.compile(rf"{_flex_regex(fix['phrase'])}[^().]{{0,40}}?(\(\s*{re.escape(fix['old'])}\s*\))")
        for p, t_nodes, text in list(_doc_paragraphs(doc)):
            for m in reversed(list(rx.finditer(text))):
                _replace_span(t_nodes, m.start(1), m.end(1), fix["new"])
                changes.append(f"«{m.group(0)}» → «{m.group(0)[:m.start(1) - m.start()]}{fix['new']}»")
    if not words:
        return changes
    for p, t_nodes, text in list(_doc_paragraphs(doc)):
        for old, new in words.items():
            hits = list(_WORD_RX(old).finditer(text))
            for m in reversed(hits):
                _replace_span(t_nodes, m.start(), m.end(), new)
            if hits:
                changes.append(f"'{old}' → '{new}' ×{len(hits)}: «{text.strip()[:110]}»")
                text = "".join(t.text or "" for t in t_nodes)
        if stop_after is not None and p is stop_after:
            break
    return changes


def detect_template(kpi_path: str):
    """
    (report type, '4G' count) of a KPI report: TEMPLATE_DETECT 'template' (2G-4G) when its word is written
    at least min_count times in the report, else the default (2G-3G). (None, 0) if the file can't be read.
    """
    det = config.TEMPLATE_DETECT
    try:
        text = "\n".join(t for _, _, t in _doc_paragraphs(Document(kpi_path)))
    except Exception:
        return None, 0
    n = len(_WORD_RX(det["word"]).findall(text))
    return (det["template"] if n >= det["min_count"] else config.TEMPLATE_DEFAULT), n


def pick_template(kpi_path=None, dt_path=None):
    """(report type, why): from the KPI report ('4G' count), else from the Drive Test file's layout."""
    if kpi_path:
        name, n = detect_template(kpi_path)
        if name:
            return name, f"'{config.TEMPLATE_DETECT['word']}' written {n} time(s) in {os.path.basename(kpi_path)}"
    if dt_path:
        name, _ = dt_template_of(dt_path)
        if name:
            return name, f"the Drive Test file {os.path.basename(dt_path)} has the {name} layout"
    return config.TEMPLATE_DEFAULT, "default (nothing to detect it from)"


_NO_DT = {"on": False}


def no_dt_mode() -> bool:
    """True when the job has no drive test (security reasons): the report is made from the Weekly data only."""
    return _NO_DT["on"]


def set_no_dt(on: bool):
    _NO_DT["on"] = bool(on)


def template_file_name(name: str) -> str:
    """The report type's template file name: 'template_file_no_dt' (…_no_kpi.docx) when there is no drive test."""
    t = config.TEMPLATES[name]
    return t["template_file_no_dt"] if no_dt_mode() and t.get("template_file_no_dt") else t["template_file"]


def template_file_for(word_path: str, name: str) -> str:
    """The report type's Word template (template_file_name) in the same folder as word_path (else word_path)."""
    folder = os.path.dirname(os.path.abspath(word_path)) if word_path else ""
    candidate = os.path.join(folder, template_file_name(name)) if folder else ""
    return candidate if candidate and os.path.isfile(candidate) else word_path


def find_anchor_paragraph(doc):
    """Returns (body-level paragraph element, end offset of the phrase in its text) or None."""
    rx = _anchor_regex()
    for el in doc.element.body.iterchildren(qn("w:p")):
        m = rx.search(_para_text(el))
        if m:
            return el, m.end()
    return None


def text_ordinal(path: str):
    """The year ordinal written inside a report ('لتشغيل السنة الاولي' -> 0): the most common one, or None."""
    try:
        idxs = [_ordinal_index(h["old"]) for h in find_text_ordinals(Document(path)) if h["is_year"]]
    except Exception:
        return None
    idxs = [i for i in idxs if i is not None]
    return max(set(idxs), key=idxs.count) if idxs else None


def report_ordinal(path: str):
    """
    (index, how) - the year ordinal from the file name ('name'), else from inside the file ('text').
    A first-year job (no year anywhere, the final report has the go-live date) gives (-1, 'golive'):
    the report before السنة الأولى. A KPI report gets that from the go-live final report next to it.
    (None, None) when nothing is found.
    """
    hit = find_ordinal(os.path.splitext(os.path.basename(path))[0])
    if hit:
        return hit[1], "name"
    idx = text_ordinal(path)
    if idx is not None:
        return idx, "text"
    if golive_info(path) or golive_final_next_to(path):
        return -1, "golive"
    return None, None


def year_label(idx) -> str:
    """'السنة الثانية', or the go-live state (-1) of a first-year job."""
    if idx == -1:
        return "go-live report (انشاء - no year yet)"
    return f"السنة {config.PREVIOUS_REPORT['ordinals'][idx]}"


def _name_ordinal(path: str) -> int:
    idx, _ = report_ordinal(path)
    return -1 if idx is None else idx


def pick_source_by_ordinal(paths: list, want_idx=None):
    """
    Chooses last year's file among candidates. With a wanted output year (want_idx) it prefers the file
    whose ordinal is want_idx - 1, then the closest one below it; otherwise the highest ordinal.
    """
    if want_idx is not None:
        below = [p for p in paths if _name_ordinal(p) < want_idx]
        if below:
            return max(below, key=_name_ordinal)
    return max(paths, key=_name_ordinal)


def find_previous_report(folder: str, exclude_paths=(), want_idx=None):
    """
    Searches the folder for last year's report: name ~ 'مؤشرات الجودة' AND contains the anchor phrase.
    Returns (best_path, all_valid_paths, n_name_matches). best: see pick_source_by_ordinal.
    """
    cfg = config.PREVIOUS_REPORT
    excluded = {os.path.normcase(os.path.abspath(p)) for p in exclude_paths if p}
    name_hits = [
        os.path.join(folder, f) for f in os.listdir(folder)
        if f.lower().endswith(".docx") and not f.startswith("~$")
        and os.path.normcase(os.path.join(folder, f)) not in excluded
        and not re.search(r"[\s_\-]*edited\s*$", os.path.splitext(f)[0], re.IGNORECASE)  # our own outputs
        and name_matches_keyword(f, cfg["name_keyword"], cfg.get("name_fuzzy_cutoff", 0.8))
    ]
    valid = []
    for path in name_hits:
        try:
            doc = Document(path)
            if find_anchor_paragraph(doc) or find_kpi_heading(doc) is not None:  # 2nd: made without a drive test
                valid.append(path)
        except Exception:
            continue
    if not valid:
        return None, [], len(name_hits)
    return pick_source_by_ordinal(valid, want_idx), valid, len(name_hits)


R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _trim_paragraph_after(p_elm, end_offset: int):
    """Removes any text in the anchor paragraph that comes after the phrase."""
    pos = 0
    for t in p_elm.iter(qn("w:t")):
        txt = t.text or ""
        if pos >= end_offset:
            t.text = ""
        elif pos + len(txt) > end_offset:
            t.text = txt[:end_offset - pos]
        pos += len(txt)


def _drop_unused_rels(doc):
    """After deleting content, removes image/hyperlink relationships nothing points to (keeps the file small)."""
    used = {v for el in doc.element.iter() for k, v in el.attrib.items() if k.startswith(R_NS)}
    for rId, rel in list(doc.part.rels.items()):
        if rId not in used and rel.reltype in (RT.IMAGE, RT.HYPERLINK):
            doc.part.rels.pop(rId)


def _import_element(el, src_part, dst_part, warnings_list):
    """Re-maps relationship ids (images, links) of an element copied from the template into the report."""
    for node in list(el.iter()):
        for k, v in list(node.attrib.items()):
            if not k.startswith(R_NS):
                continue
            rel = src_part.rels.get(v)
            if rel is None:
                continue
            if rel.is_external:
                node.set(k, dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True))
            elif rel.reltype == RT.IMAGE:
                new_rid, _ = dst_part.get_or_add_image(io.BytesIO(rel.target_part.blob))
                node.set(k, new_rid)
            else:
                # Unsupported embedded object (chart, OLE...) - drop its run to keep the file valid
                run = next((a for a in node.iterancestors(qn("w:r"))), None)
                target = run if run is not None else node
                if target.getparent() is not None:
                    target.getparent().remove(target)
                warnings_list.append(f"[Template] Skipped an embedded object of type '{rel.reltype.rsplit('/', 1)[-1]}'")
                break


def _copy_missing_styles(src_doc, dst_doc, elements):
    used = set()
    for el in elements:
        for node in el.iter(qn("w:pStyle"), qn("w:rStyle"), qn("w:tblStyle")):
            used.add(node.get(qn("w:val")))
    dst_styles = dst_doc.styles.element
    existing = {s.get(qn("w:styleId")) for s in dst_styles.iterchildren(qn("w:style"))}
    for s in src_doc.styles.element.iterchildren(qn("w:style")):
        sid = s.get(qn("w:styleId"))
        if sid in used and sid not in existing:
            dst_styles.append(copy.deepcopy(s))


def _renumber_drawing_ids(doc):
    """Gives every drawing a unique id (duplicates can make Word complain the file is corrupt)."""
    for i, docpr in enumerate(doc.element.body.iter(qn("wp:docPr")), start=1):
        docpr.set("id", str(i))


def remove_tables_before_anchor(p_elm) -> list:
    """
    Last year's results table right BEFORE the anchor phrase (first-year reports: 'Call Attempts' table, then
    the phrase) - only empty paragraphs between. The template brings the new one. Returns the changes.
    """
    words = [w.lower() for w in config.PREVIOUS_REPORT.get("remove_tables_before_anchor", [])]
    changes = []
    el = p_elm.getprevious()
    while el is not None and words:
        text = "".join(t.text or "" for t in el.iter(qn("w:t")))
        prev = el.getprevious()
        if el.tag == qn("w:p") and not text.strip() and not list(el.iter(qn("w:drawing"))):
            el = prev
            continue
        if el.tag == qn("w:tbl") and any(w in text.lower() for w in words):
            el.getparent().remove(el)
            changes.append(f"Removed last year's table before the anchor phrase: «{' '.join(text.split())[:60]}»")
            el = prev
            continue
        break
    return changes


def _el_text(el) -> str:
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def find_kpi_heading(doc):
    """The 'Key Performance Indicators' heading paragraph (NO_DRIVE_TEST 'kpi_heading'), or None."""
    target = " ".join(config.NO_DRIVE_TEST["kpi_heading"].split()).lower()
    for el in doc.element.body.iterchildren(qn("w:p")):
        if " ".join(_el_text(el).split()).lower() == target:
            return el
    return None


def kept_part_end(doc):
    """Last kept element of last year's report: the anchor paragraph, else the one before the KPI heading."""
    anchor = find_anchor_paragraph(doc)
    if anchor:
        return anchor[0]
    heading = find_kpi_heading(doc)
    return heading.getprevious() if heading is not None else None


def cut_report_for_template(doc, no_dt: bool = False) -> tuple:
    """
    Cuts last year's KPI report where the new template's content goes. Returns (element to insert after, changes).
    - with a drive test: after the anchor phrase (first-year 'Call Attempts' table before it removed)
    - no drive test: the drive test part goes too - 'The results of the drive test ...:', last year's calls
      table and the anchor sentence - so the charts follow 'The area is covered by ...'
    - last year's report was made without a drive test (no anchor): cut before its 'Key Performance Indicators'
    """
    body = doc.element.body
    changes = []

    def drop_from(el):  # el and everything after it (the final section properties = page setup stay)
        for x in [el] + list(el.itersiblings()):
            if x.tag != qn("w:sectPr"):
                body.remove(x)

    anchor = find_anchor_paragraph(doc)
    if not anchor:
        heading = find_kpi_heading(doc)
        if heading is None or heading.getprevious() is None:
            raise ReportAutomationError("Neither the anchor phrase nor the "
                                        f"'{config.NO_DRIVE_TEST['kpi_heading']}' heading is in last year's report")
        before = heading.getprevious()
        drop_from(heading)
        if not no_dt:
            changes.append("⚠ Last year's report was made WITHOUT a drive test: its drive test lines ('The results of "
                           "the drive test that has been done by ...') are missing - please add them above the tables")
        return before, changes

    p_elm, end_offset = anchor
    if not no_dt:
        changes += remove_tables_before_anchor(p_elm)
        _trim_paragraph_after(p_elm, end_offset)
        for x in list(p_elm.itersiblings()):
            if x.tag != qn("w:sectPr"):
                body.remove(x)
        return p_elm, changes

    phrases = [ph.lower() for ph in config.NO_DRIVE_TEST["cut_phrases"]]
    cut, pending, intro, el = [p_elm], [], None, p_elm.getprevious()
    while el is not None:  # back over empty paragraphs / tables to the drive test intro line
        text = " ".join(_el_text(el).split())
        if el.tag == qn("w:tbl") or (el.tag == qn("w:p") and not text and not list(el.iter(qn("w:drawing")))):
            pending.append(el)
            el = el.getprevious()
            continue
        if el.tag == qn("w:p") and any(text.lower().startswith(ph) for ph in phrases):
            intro = el
        break
    if intro is not None:
        cut += pending + [intro]
        changes.append(f"No drive test: removed «{' '.join(_el_text(intro).split())[:80]}»")
    else:
        words = [w.lower() for w in config.PREVIOUS_REPORT.get("remove_tables_before_anchor", [])]
        cut += [x for x in pending if x.tag == qn("w:tbl") and any(w in _el_text(x).lower() for w in words)]
        changes.append("⚠ No drive test: the line 'The results of the drive test ...' was not found before the "
                       "anchor sentence - please check the text above the charts")
    n_tables = sum(1 for x in cut if x.tag == qn("w:tbl"))
    if n_tables:
        changes.append(f"No drive test: removed last year's drive test table ({n_tables})")
    changes.append(f"No drive test: removed «{' '.join(_el_text(p_elm).split())[:80]}…»")
    children = list(body.iterchildren())
    before = children[min(children.index(x) for x in cut) - 1] if min(children.index(x) for x in cut) > 0 else None
    if before is None:
        raise ReportAutomationError("Nothing is left of last year's report before its drive test part")
    for x in cut:
        if x is not p_elm:
            body.remove(x)
    drop_from(p_elm)
    return before, changes


def merge_into_previous_report(prev_path: str, output_path: str, filled_template, warnings_list: list,
                               target_idx=None, no_dt: bool = False) -> list:
    """
    Copies last year's report, deletes everything after the anchor phrase (text, tables, images) - with no drive
    test also the drive test part before it (cut_report_for_template) - bumps year ordinals in the remaining text
    (السنة الثانية -> السنة الثالثة), then inserts the whole filled template there and saves to output_path.
    Returns the list of changes made inside the text.
    """
    doc = Document(prev_path)
    p_elm, removed = cut_report_for_template(doc, no_dt)
    _drop_unused_rels(doc)

    # 2. Increment year ordinals in what is left of last year's text (body + headers/footers);
    #    2G-4G reports: '3G' -> '4G' in it
    text_changes = apply_text_ordinals(find_text_ordinals(doc, target_idx=target_idx))
    text_changes += replace_template_words(doc)
    text_changes += removed

    # 3. Insert the filled template's content right after the phrase
    src_children = [el for el in filled_template.element.body.iterchildren() if el.tag != qn("w:sectPr")]
    _copy_missing_styles(filled_template, doc, src_children)
    insert_after = p_elm
    for src_el in src_children:
        new_el = copy.deepcopy(src_el)
        for sp in new_el.iter(qn("w:sectPr")):  # section breaks would reference template headers/footers
            sp.getparent().remove(sp)
        _import_element(new_el, filled_template.part, doc.part, warnings_list)
        insert_after.addnext(new_el)
        insert_after = new_el

    _renumber_drawing_ids(doc)
    _ensure_parent(output_path)
    doc.save(output_path)
    return text_changes


def fill_template(word_path: str, text_map: dict, image_map: dict):
    """Opens the Word template and replaces all {{tags}} with values/charts. Returns the Document (unsaved)."""
    doc = Document(word_path)
    img_width = config.CHART_STYLE["word_image_width_inches"]

    for p in doc.paragraphs:
        replace_in_paragraph(p, text_map, image_map, img_width)

    def process_tables(tables):
        for table in tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        replace_in_paragraph(p, text_map, image_map, img_width)
                    if cell.tables:
                        process_tables(cell.tables)

    process_tables(doc.tables)
    return doc


def populate_word_template(word_path: str, output_path: str, text_map: dict, image_map: dict):
    _ensure_parent(output_path)
    fill_template(word_path, text_map, image_map).save(output_path)


# ==========================================
# FINAL COMMITTEE REPORT (تقرير نهائى): DETECTION & YEAR UPDATE
# ==========================================
AR_DIGITS = "٠١٢٣٤٥٦٧٨٩"
_TO_WESTERN = str.maketrans(AR_DIGITS, "0123456789")
_TO_ARABIC = str.maketrans("0123456789", AR_DIGITS)
_D = "[0-9٠-٩]"
_DATE_RX = rf"({_D}{{1,2}})\s*/\s*({_D}{{1,2}})\s*/\s*({_D}{{4}})"
_FLEX = {"ا": "[اأإآ]", "أ": "[اأإآ]", "إ": "[اأإآ]", "آ": "[اأإآ]",
         "ي": "[يى]", "ى": "[يى]", "ة": "[ةه]", "ه": "[ةه]"}


_MARKS = "ـً-ٰٟ"  # tatweel + tashkeel (ـ ً ٌ ٍ َ ُ ِ ّ ْ ...)


def _flex_regex(phrase: str) -> str:
    """Regex for an Arabic phrase that tolerates أ/ا, ى/ي, ة/ه variants, tatweel, diacritics and extra spaces."""
    phrase = re.sub(f"[{_MARKS}]", "", phrase)
    words = [(f"[{_MARKS}]*".join(_FLEX.get(c, re.escape(c)) for c in w)) + f"[{_MARKS}]*" for w in phrase.split()]
    return r"\s+".join(words)


def _doc_paragraphs(doc):
    """Every paragraph element (body, tables, text boxes, headers/footers) with its own text nodes and text."""
    for container in _text_containers(doc):
        for p in container.iter(qn("w:p")):
            t_nodes = _own_text_nodes(p)
            yield p, t_nodes, "".join(t.text or "" for t in t_nodes)


def _is_final_report_name(file_name: str) -> bool:
    name = normalize_arabic(os.path.splitext(file_name)[0])
    return any(normalize_arabic(k) in name for k in config.FINAL_REPORT["name_keywords"])


def _has_content_phrase(doc) -> bool:
    key = normalize_arabic(config.FINAL_REPORT["content_phrase"])
    return any(key in normalize_arabic(text) for _, _, text in _doc_paragraphs(doc))


def find_final_report(folder: str, want_idx=None):
    """
    Last year's final report: name has نهائى/نهائي (± ال), the text has 'لجنة استلام الشركات', and a year
    ordinal is found - in the file name, or else inside the text ('لتشغيل السنة الاولي'). EDITED outputs are ignored.
    Returns (best_path or None, valid_paths, reason_if_none).
    """
    names = [f for f in os.listdir(folder)
             if f.lower().endswith(".docx") and not f.startswith("~$") and _is_final_report_name(f)
             and not re.search(r"[\s_\-]*edited\s*$", os.path.splitext(f)[0], re.IGNORECASE)]
    if not names:
        return None, [], "no .docx with 'نهائي' / 'نهائى' in its name"
    with_phrase, unreadable = [], []
    for f in names:
        try:
            if _has_content_phrase(Document(os.path.join(folder, f))):
                with_phrase.append(os.path.join(folder, f))
        except Exception:
            unreadable.append(f)
    if not with_phrase:
        if unreadable:
            return None, [], f"could not open {', '.join(unreadable)} - is it damaged?"
        listed = ", ".join(names)
        return None, [], f"found {listed}, but it does not contain '{config.FINAL_REPORT['content_phrase']}'"
    valid = [p for p in with_phrase if report_ordinal(p)[0] is not None]
    if not valid:
        listed = ", ".join(os.path.basename(p) for p in with_phrase)
        return None, [], (f"found {listed}, but no year (السنة الأولى ...) in its name or text, "
                          f"and no go-live date after '{config.FINAL_REPORT['golive']['phrase']} (...)'")
    return pick_source_by_ordinal(valid, want_idx), valid, None


def _shift_year(year_text: str, shift: int) -> str:
    """'2024' -> '2025', '٢٠٢٤' -> '٢٠٢٥' (keeps the digit style of the original)."""
    new = str(int(year_text.translate(_TO_WESTERN)) + shift)
    return new.translate(_TO_ARABIC) if any(c in AR_DIGITS for c in year_text) else new


_RPR_AFTER_RTL = {qn(f"w:{t}") for t in ("cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath")}


def _set_rtl(run):
    """Marks a run right-to-left (Word then shows its digits as Arabic numerals, like the report's other dates)."""
    rpr = run.find(qn("w:rPr"))
    if rpr is None:
        rpr = run.makeelement(qn("w:rPr"), {})
        run.insert(0, rpr)
    if rpr.find(qn("w:rtl")) is not None:
        return
    rtl = rpr.makeelement(qn("w:rtl"), {})
    nxt = next((c for c in rpr if c.tag in _RPR_AFTER_RTL), None)  # keep the schema order
    if nxt is not None:
        nxt.addprevious(rtl)
    else:
        rpr.append(rtl)


def _write_rtl(t_nodes, start: int, end: int, new_text: str):
    """
    Replaces [start, end) with new_text in ONE run, marked right-to-left. A date split over runs with mixed
    directions (some digits shown Arabic, some English, out of order) becomes a single clean Arabic date.
    """
    pos, first = 0, None
    for t in t_nodes:
        s, e = pos, pos + len(t.text or "")
        pos = e
        if e > start and s < end:
            first = t
            break
    _replace_span(t_nodes, start, end, new_text)
    if first is not None and first.getparent() is not None:
        _set_rtl(first.getparent())


def _date_text(day, like: str = "") -> str:
    """'7/12/2026' - in Arabic-Indic digits when the old date had any (also a mixed one)."""
    text = f"{day.day}/{day.month}/{day.year}"
    return text.translate(_TO_ARABIC) if any(c in AR_DIGITS for c in like) else text


def shift_period_years(doc, shift: int) -> list:
    """'في الفترة من 13/7/2024 حتى 12/7/2025' -> '... 13/7/2025 حتى 12/7/2026'. Returns descriptions."""
    cfg = config.FINAL_REPORT
    joiners = "|".join(_flex_regex(j) for j in cfg["period_joiners"])
    rx = re.compile(rf"{_flex_regex(cfg['period_start'])}\s*{_DATE_RX}\s*(?:{joiners})\s*{_DATE_RX}")
    changes = []
    for p, t_nodes, text in _doc_paragraphs(doc):
        for m in reversed(list(rx.finditer(text))):
            for g in (4, 1):  # end date first so offsets stay valid even if a length changes
                old = text[m.start(g):m.end(g + 2)]
                d, mo, y = (int(m.group(i).translate(_TO_WESTERN)) for i in (g, g + 1, g + 2))
                new = f"{d}/{mo}/{y + shift}"
                if any(c in AR_DIGITS for c in old):
                    new = new.translate(_TO_ARABIC)
                _write_rtl(t_nodes, m.start(g), m.end(g + 2), new)
            new_text = "".join(t.text or "" for t in t_nodes)
            changes.append(f"«{m.group(0)}» → «{new_text[m.start():m.end()]}»")
    return list(reversed(changes))


_RPR_AFTER_HIGHLIGHT = {qn(f"w:{t}") for t in ("u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl",
                                                "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath")}


def _set_highlight(run, color):
    """Sets the run's highlight color (None removes the highlight)."""
    rpr = run.find(qn("w:rPr"))
    if rpr is None:
        if color is None:
            return
        rpr = run.makeelement(qn("w:rPr"), {})
        run.insert(0, rpr)
    for old in rpr.findall(qn("w:highlight")):
        rpr.remove(old)
    if color is None:
        return
    hl = rpr.makeelement(qn("w:highlight"), {qn("w:val"): color})
    nxt = next((c for c in rpr if c.tag in _RPR_AFTER_HIGHLIGHT), None)  # keep the schema order
    if nxt is not None:
        nxt.addprevious(hl)
    else:
        rpr.append(hl)


def _highlight_span(p_elm, start: int, end: int, color: str):
    """Highlights characters [start, end) of the paragraph, splitting runs so only that text is colored."""
    pos = 0
    runs = [r for r in p_elm.iter(qn("w:r")) if next(r.iterancestors(qn("w:p")), None) is p_elm]
    for r in runs:
        ts = r.findall(qn("w:t"))
        txt = "".join(t.text or "" for t in ts)
        s, e = pos, pos + len(txt)
        pos = e
        if not txt or e <= start or s >= end:
            continue
        a, b = max(start, s) - s, min(end, e) - s
        simple = len(ts) == 1 and all(c.tag in (qn("w:rPr"), qn("w:t")) for c in r)
        if (a, b) == (0, len(txt)) or not simple:
            _set_highlight(r, color)
            continue
        for piece, colored in ((txt[:a], False), (txt[a:b], True), (txt[b:], False)):
            if piece:
                nr = copy.deepcopy(r)
                t = nr.find(qn("w:t"))
                t.text = piece
                t.set(qn("xml:space"), "preserve")
                if colored:
                    _set_highlight(nr, color)
                r.addprevious(nr)
        r.getparent().remove(r)


def highlight_phrase_dates(doc, new_date=None, phrases=None) -> tuple:
    """
    The date after each configured phrase: highlighted (to be filled in later), or - when new_date is
    given (the day the KPIs arrived by email) - replaced by it and un-highlighted.
    Returns (found descriptions, phrases not found).
    """
    cfg = config.FINAL_REPORT
    found, missing = [], []
    for phrase in (cfg["highlight_phrases"] if phrases is None else phrases):
        rx = re.compile(rf"{_flex_regex(phrase)}\s*{_DATE_RX}")
        hits = 0
        for p, t_nodes, text in list(_doc_paragraphs(doc)):
            for m in reversed(list(rx.finditer(text))):
                if new_date is None:
                    _highlight_span(p, m.start(1), m.end(3), cfg["highlight_color"])
                    found.append(f"«{m.group(0)}»")
                else:
                    old = text[m.start(1):m.end(3)]
                    new = _date_text(new_date, old)
                    _write_rtl(t_nodes, m.start(1), m.end(3), new)
                    _highlight_span(p, m.start(1), m.start(1) + len(new), None)  # last year's highlight off
                    for r in p.iter(qn("w:r")):  # runs emptied by the replacement keep no highlight either
                        if not "".join(t.text or "" for t in r.findall(qn("w:t"))):
                            _set_highlight(r, None)
                    found.append(f"«{phrase} {old}» → «{new}»")
                hits += 1
        if not hits:
            missing.append(phrase)
    return found, missing


def set_report_date(doc, day=None) -> list:
    """'قامت اللجنة بإعداد هذا التقرير بتاريخ 3/11/2026' -> today's date (keeps Arabic/Western digits)."""
    day = day or datetime.date.today()
    rx = re.compile(rf"{_flex_regex(config.FINAL_REPORT['report_date_phrase'])}\s*{_DATE_RX}")
    changes = []
    for p, t_nodes, text in list(_doc_paragraphs(doc)):
        for m in reversed(list(rx.finditer(text))):
            old = text[m.start(1):m.end(3)]
            new = _date_text(day, old)
            _write_rtl(t_nodes, m.start(1), m.end(3), new)
            changes.append(f"«{old}» → «{new}»")
    return changes


def _period_regex():
    cfg = config.FINAL_REPORT
    joiners = "|".join(_flex_regex(j) for j in cfg["period_joiners"])
    return re.compile(rf"{_flex_regex(cfg['period_start'])}\s*{_DATE_RX}\s*(?:{joiners})\s*{_DATE_RX}")


def report_periods(path: str) -> list:
    """Every 'في الفترة من D/M/Y حتى D/M/Y' in a report: [(text, start date or None, end date or None)], unique."""
    out = {}
    for _, _, text in _doc_paragraphs(Document(path)):
        for m in _period_regex().finditer(text):
            dates = []
            for g in (1, 4):
                d, mth, y = (int(m.group(g + i).translate(_TO_WESTERN)) for i in range(3))
                try:
                    dates.append(datetime.date(y, mth, d))
                except ValueError:
                    dates.append(None)
            key = f"{m.group(1)}/{m.group(2)}/{m.group(3)} → {m.group(4)}/{m.group(5)}/{m.group(6)}"
            out.setdefault(key, (key, *dates))
    return list(out.values())


def check_period_vs_weekly(final_path: str, wk_start, wk_end) -> list:
    """
    Compares the final report's period(s) with the Weekly OSS file's first / last date.
    Returns warnings when either end is period_max_gap_days or more apart (empty list = OK).
    """
    if not final_path or not os.path.isfile(final_path):
        return []
    max_gap = config.FINAL_REPORT.get("period_max_gap_days", 7)
    if wk_start is None or wk_end is None:
        return ["Could not read the Weekly OSS dates - the period was not checked"]
    ws, we = pd.Timestamp(wk_start).date(), pd.Timestamp(wk_end).date()
    weekly_txt = f"{ws.day}/{ws.month}/{ws.year} → {we.day}/{we.month}/{we.year}"
    warnings = []
    for text, start, end in report_periods(final_path):
        if start is None or end is None:
            warnings.append(f"Period «{text}» has an impossible date - please check it")
            continue
        gaps = []
        if abs((start - ws).days) >= max_gap:
            gaps.append(f"start {abs((start - ws).days)} days apart")
        if abs((end - we).days) >= max_gap:
            gaps.append(f"end {abs((end - we).days)} days apart")
        if gaps:
            warnings.append(f"Final report period:  {text}\nWeekly OSS data:       {weekly_txt}\n"
                            f"→ {', '.join(gaps).capitalize()}")
    return warnings


# ---------- First-year jobs: the final report has the go-live date instead of a year ----------
def _golive_regex():
    g = config.FINAL_REPORT["golive"]
    months = "|".join(_flex_regex(m) for m in sorted(g["months"], key=len, reverse=True))
    date = (rf"(?P<d>{_D}{{1,2}})\s*(?:/\s*(?P<m>{_D}{{1,2}})\s*/|\s+(?P<mon>{months})\s+)\s*(?P<y>{_D}{{4}})")
    # phrase + '(20 – 23/24)' + a few words without digits ('بدءً من تاريخ') + the go-live date
    return re.compile(rf"{_flex_regex(g['phrase'])}\s*\([^()]{{0,40}}\)(?P<mid>[^0-9٠-٩.()]{{0,40}}?)\s*{date}")


def find_golive(doc):
    """
    The go-live sentence of a first-year final report:
    '... بالجودة المطلوبة طبقاً لكراسة ... رقم (20 – 23/24) بدءً من تاريخ 6 ابريل 2025' (or 6/4/2025).
    Returns {p, t_nodes, start, end, old, date, arabic_digits} (start/end = the part after the brackets) or None.
    A sentence that already says 'لتشغيل السنة ... في الفترة من' is not a go-live sentence.
    """
    months = {normalize_arabic(k): v for k, v in config.FINAL_REPORT["golive"]["months"].items()}
    num = lambda s: int(s.translate(_TO_WESTERN))
    rx = _golive_regex()
    for p, t_nodes, text in _doc_paragraphs(doc):
        for m in rx.finditer(text):
            mid = normalize_arabic(m.group("mid"))
            if "سنه" in mid or "فتره" in mid:
                continue
            month = num(m.group("m")) if m.group("m") else months.get(normalize_arabic(m.group("mon")))
            try:
                day = datetime.date(num(m.group("y")), month, num(m.group("d")))
            except (TypeError, ValueError):
                continue
            return {"p": p, "t_nodes": t_nodes, "start": m.start("mid"), "end": m.end("y"),
                    "old": text[m.start("mid"):m.end("y")].strip(), "date": day,
                    "arabic_digits": any(c in AR_DIGITS for c in m.group("d") + m.group("y"))}
    return None


_GOLIVE_CACHE = {}


def golive_info(path: str):
    """Go-live date of a first-year final report (no year ordinal in its text + the go-live sentence), else None."""
    if not path or not _is_final_report_name(os.path.basename(path)):
        return None
    try:
        key = (os.path.normcase(os.path.abspath(path)), os.path.getmtime(path))
    except OSError:
        return None
    if key not in _GOLIVE_CACHE:
        try:
            doc = Document(path)
            has_year = any(h["is_year"] for h in find_text_ordinals(doc))
            hit = None if has_year else find_golive(doc)
            _GOLIVE_CACHE[key] = hit["date"] if hit else None
        except Exception:
            _GOLIVE_CACHE[key] = None
    return _GOLIVE_CACHE[key]


def golive_final_next_to(path: str):
    """For a KPI report without any year: the first-year (go-live) final report in the same folder, or None."""
    if not path or _is_final_report_name(os.path.basename(path)):
        return None
    folder = os.path.dirname(os.path.abspath(path))
    try:
        files = os.listdir(folder)
    except OSError:
        return None
    for f in files:
        if (f.lower().endswith(".docx") and not f.startswith("~$") and _is_final_report_name(f)
                and not re.search(r"[\s_\-]*edited\s*$", os.path.splitext(f)[0], re.IGNORECASE)
                and golive_info(os.path.join(folder, f))):
            return os.path.join(folder, f)
    return None


def _add_years(day: datetime.date, n: int) -> datetime.date:
    try:
        return day.replace(year=day.year + n)
    except ValueError:  # 29 February
        return day.replace(year=day.year + n, day=28)


def golive_period(golive: datetime.date, idx: int) -> tuple:
    """Period of year idx (0 = السنة الأولى) after the go-live day: 6/4/2025 -> (6/4/2025, 5/4/2026)."""
    return _add_years(golive, idx), _add_years(golive, idx + 1) - datetime.timedelta(days=1)


def _new_paragraph_after(p_elm, text: str):
    """Adds a paragraph after p_elm with the same paragraph + first-run formatting (no list number, no highlight)."""
    new_p = p_elm.makeelement(qn("w:p"), {})
    ppr = p_elm.find(qn("w:pPr"))
    if ppr is not None:
        ppr = copy.deepcopy(ppr)
        for child in ppr.findall(qn("w:numPr")) + ppr.findall(qn("w:sectPr")):
            ppr.remove(child)
        new_p.append(ppr)
    run = new_p.makeelement(qn("w:r"), {})
    src = next((r for r in p_elm.iter(qn("w:r")) if (r.findtext(qn("w:t")) or "").strip()), None)
    if src is not None and src.find(qn("w:rPr")) is not None:
        run.append(copy.deepcopy(src.find(qn("w:rPr"))))
        _set_highlight(run, None)
    t = run.makeelement(qn("w:t"), {})
    t.text = text
    t.set(qn("xml:space"), "preserve")
    run.append(t)
    new_p.append(run)
    p_elm.addnext(new_p)


def apply_golive(doc, idx: int) -> tuple:
    """
    First-year final report -> year idx (0 = السنة الأولى):
    - the go-live sentence 'رقم (..) بدءً من تاريخ 6 ابريل 2025' -> 'رقم (..) لتشغيل السنة الأولى في الفترة من
      6/4/2025 حتى 5/4/2026'
    - 'بالجودة المطلوبة' must occur quality_count (3) times: the FIRST one gets the same period after it
    - the closing line is added after the sentence if the report does not have it
    Returns (changes, warnings, info {date, idx, start, end}).
    """
    cfg, g = config.FINAL_REPORT, config.FINAL_REPORT["golive"]
    changes, warnings = [], []
    hit = find_golive(doc)
    if not hit:
        return changes, ["Go-live date not found - the period / year were NOT written"], None
    start, end = golive_period(hit["date"], idx)
    fmt = lambda d: (f"{d.day}/{d.month}/{d.year}".translate(_TO_ARABIC) if hit["arabic_digits"]
                     else f"{d.day}/{d.month}/{d.year}")
    period = f"{cfg['period_start']} {fmt(start)} {cfg['period_joiners'][0]} {fmt(end)}"
    year_text = g["year_text"].format(ordinal=config.PREVIOUS_REPORT["ordinals"][idx], period=period)

    q_rx = re.compile(_flex_regex(g["quality_phrase"]))
    occurrences = [(p, t_nodes, text, m) for p, t_nodes, text in _doc_paragraphs(doc) for m in q_rx.finditer(text)]

    _write_rtl(hit["t_nodes"], hit["start"], hit["end"], " " + year_text)
    changes.append(f"«{hit['old']}» → «{year_text}»")

    # The one right after 'إنشاء وتشغيل ...' (same paragraph); else the first one when there are exactly quality_count
    a_rx = re.compile("|".join(_flex_regex(a) for a in g.get("quality_anchors", [])) or r"(?!)")
    anchored = [o for o in occurrences if o[0] is not hit["p"] and a_rx.search(o[2][:o[3].start()])]
    want = g.get("quality_count", 3)
    if not anchored and len(occurrences) != want:
        warnings.append(f"'{g['quality_phrase']}' was not found after «{' / '.join(g.get('quality_anchors', []))}» "
                        f"and was found {len(occurrences)} time(s) instead of {want} - "
                        f"the period was NOT added after it, please check")
    else:
        p, t_nodes, text, m = anchored[0] if anchored else occurrences[0]
        after = text[m.end():m.end() + 30]
        if p is hit["p"]:
            warnings.append(f"The first '{g['quality_phrase']}' is the go-live sentence itself - nothing added")
        elif re.match(rf"\s*(?:{_flex_regex(cfg['period_start'])}|{_flex_regex('من')})?\s*{_DATE_RX}", after):
            warnings.append(f"The first '{g['quality_phrase']}' already has a period after it - left as it is")
        else:
            _write_rtl(t_nodes, m.end() - 1, m.end(), text[m.end() - 1] + " " + period)
            changes.append(f"«{g['quality_phrase']}» (1st) → «{g['quality_phrase']} {period}»")

    line = g.get("closing_line", "")
    if line and not any(normalize_arabic(line) in normalize_arabic(t) for _, _, t in _doc_paragraphs(doc)):
        _new_paragraph_after(hit["p"], line)
        changes.append(f"Added the closing line «{line}»")
    return changes, warnings, {"date": hit["date"], "idx": idx, "start": start, "end": end}


def describe_golive(info: dict) -> str:
    d = lambda x: f"{x.day}/{x.month}/{x.year}"
    named = " (file name says انشاء too)" if info.get("named") else ""
    return (f"First-year job{named}: no year in the report, went live on {d(info['date'])} → "
            f"السنة {config.PREVIOUS_REPORT['ordinals'][info['idx']]} = {d(info['start'])} → {d(info['end'])}")


def dt_source(dt_path) -> tuple:
    """
    Who made the drive test: ('ours', why) when the file has one of FINAL_REPORT drive_test 'ours_markers'
    in a sheet name or header, ('company', why) for any other recognized DT layout, (None, why) otherwise.
    """
    if not dt_path or not os.path.isfile(dt_path):
        return None, "no Drive Test file"
    markers = [m.strip().lower() for m in config.FINAL_REPORT["drive_test"].get("ours_markers", []) if m.strip()]
    if markers:
        try:
            xls = excel_file(dt_path)
            names = [s.lower() for s in xls.sheet_names]
            for s in xls.sheet_names:
                head = pd.read_excel(xls, sheet_name=s, nrows=1)
                names += [str(c).lower() for c in head.columns]
            hit = next((m for m in markers if any(m in n for n in names)), None)
            if hit:
                return "ours", f"'{hit}' found in {os.path.basename(dt_path)}"
        except Exception:
            pass
    try:
        sheets = {x.strip().lower() for x in excel_file(dt_path).sheet_names}
    except Exception:
        sheets = set()
    known = [x for x in config.FINAL_REPORT["drive_test"].get("company_sheets", []) if x.strip().lower() in sheets]
    if len(known) >= 2:
        return "company", f"{os.path.basename(dt_path)} has the company's sheets ({', '.join(known[:3])}...)"
    if score_dt_candidate(dt_path) > 0:
        return "company", f"{os.path.basename(dt_path)} has the company's Drive Test layout"
    return None, f"{os.path.basename(dt_path)} is not a recognized Drive Test layout"


_ATTACH_NUM_RX = re.compile(r"(مرفق\s*[-–]\s*)([0-9٠-٩]+)")


def remove_dt_attachment_line(doc) -> tuple:
    """
    No drive test: deletes every paragraph with the drive test sentence ('نتائج القياس الميداني ... (مرفق-2).').
    Returns (changes, [attachment numbers of the removed lines]).
    """
    head = re.compile(_flex_regex(config.FINAL_REPORT["drive_test"]["heading"]))
    changes, nums = [], []
    for p, _, text in list(_doc_paragraphs(doc)):
        if head.search(text) and p.getparent() is not None:
            m = _ATTACH_NUM_RX.search(text)
            if m:
                nums.append(int(m.group(2).translate(_TO_WESTERN)))
            p.getparent().remove(p)
            changes.append(f"Removed the drive test line: «{' '.join(text.split())[:90]}…»")
    return changes, nums


def renumber_attachments(doc, removed: list) -> list:
    """'(مرفق -3)' -> '(مرفق -2)' for every attachment number after the removed one(s) (keeps the digit style)."""
    changes = []
    if not removed:
        return changes
    for p, t_nodes, text in list(_doc_paragraphs(doc)):
        for m in reversed(list(_ATTACH_NUM_RX.finditer(text))):
            n = int(m.group(2).translate(_TO_WESTERN))
            shift = sum(1 for r in removed if r < n)
            if not shift:
                continue
            new = str(n - shift)
            if re.search("[٠-٩]", m.group(2)):
                new = new.translate(_TO_ARABIC)
            _replace_span(t_nodes, m.start(2), m.end(2), new)
            changes.append(f"«{m.group(0)}» → «{m.group(1)}{new}»")
    return changes


def apply_dt_source(doc, source, why) -> tuple:
    """
    'نتائج القياس الميداني الذي قام به الجهاز بالمنطقة بتاريخ 25/6/2025 (مرفق-2)':
    DT from the company -> '... الذي قامت به الشركة نظراً لتعذر ... بناءاً على طلب اللجنة بتاريخ 25/6/2025 (مرفق-2)'
    (the date is then set to the KPI email day, or highlighted, by highlight_phrase_dates). Otherwise only notes.
    Returns (changes, notes, warnings).
    """
    g = config.FINAL_REPORT["drive_test"]
    head = _flex_regex(g["heading"])
    us_rx = re.compile(rf"{head}\s*(?P<who>{_flex_regex(g['by_us'])}[^0-9٠-٩()]{{0,60}}?{_flex_regex('بتاريخ')})"
                       rf"\s*{_DATE_RX}")
    co_rx = re.compile(rf"{head}\s*{_flex_regex(g.get('by_company_marker') or g['by_company'])}")
    us_hits = [(p, t, text, m) for p, t, text in _doc_paragraphs(doc) for m in us_rx.finditer(text)]
    co_found = any(co_rx.search(text) for _, _, text in _doc_paragraphs(doc))
    changes, notes, warnings = [], [], []
    who = {"company": "the COMPANY", "ours": "US (the NTRA)"}.get(source)
    if who:
        notes.append(f"Drive test made by {who}: {why}")
    if source == "none":
        notes.append(f"No drive test: {why}")
        changes, removed_nums = remove_dt_attachment_line(doc)
        if not changes:
            notes.append(f"The report has no drive test line («{g['heading']} ...») - nothing to remove")
        changes += renumber_attachments(doc, removed_nums)
        return changes, notes, warnings
    if not us_hits and not co_found:
        warnings.append(f"The drive test sentence «{g['heading']} ... (مرفق-2)» was not found - please check")
    elif source == "company":
        for p, t_nodes, text, m in reversed(us_hits):
            _replace_span(t_nodes, m.start("who"), m.end("who"), g["by_company"])
            changes.append(f"«{g['heading']} {m.group('who')}» → «{g['heading']} {g['by_company']}»")
        if co_found and not us_hits:
            notes.append("The drive test sentence already says it came from the company")
    elif source == "ours":
        if co_found:
            warnings.append("Our own drive test, but the report says the company made it "
                            f"(«{g['heading']} الذي قامت به الشركة ...») - please check (مرفق-2)")
        for _, _, _, m in us_hits:
            warnings.append(f"Our own drive test: please check «{m.group(0)}» (date left as it is)")
    else:
        warnings.append(f"Could not tell who made the drive test ({why}) - the (مرفق-2) sentence was left as it "
                        f"is, please check")
    return changes, notes, warnings


def generate_final_report(src_path: str, output_path: str, target_idx=None, delivery=None, dt_path=None,
                          no_dt: bool = False) -> dict:
    """
    Copies last year's final report and: shifts the period years (+1), sets the report date to today,
    fills the two request dates with the day the KPIs arrived by email (delivery info) or else highlights
    them, and increments the year ordinals in the text (or sets them to target_idx). Saves to output_path.
    """
    cfg = config.FINAL_REPORT
    doc = Document(src_path)
    warnings, golive = [], None
    named_golive = re.search("|".join(_flex_regex(w) for w in cfg["golive"]["name_words"]),
                             os.path.basename(src_path))
    if golive_info(src_path):  # first-year job: write the year + period from the go-live date (no +1 shift)
        periods, warnings, golive = apply_golive(doc, target_idx if target_idx is not None else 0)
        ordinals = []
        if golive:
            golive["named"] = bool(named_golive)
            if not named_golive:
                warnings.append(f"The text says first year (go-live date, no year), but the file name has no "
                                f"«{cfg['golive']['name_words'][-1]}» - please check")
    else:
        if named_golive:
            warnings.append(f"The file name says «{cfg['golive']['name_words'][-1]}» (first year) but the text "
                            f"already has a year or no go-live date - treated as a normal report, please check")
        periods = shift_period_years(doc, cfg["year_shift"])
    report_date = set_report_date(doc)
    source, why = ("none", "no drive test for this job (Weekly data only)") if no_dt else dt_source(dt_path)
    dt_changes, dt_notes, dt_warnings = apply_dt_source(doc, source, why)  # before the dates are filled
    warnings += dt_warnings
    # Both dates (the company's drive test + KPIs sentences) = the day the company sent them (KPI email)
    highlighted, not_found = highlight_phrase_dates(doc, delivery["date"] if delivery else None)
    if source != "company":  # 'طلب اللجنة بتاريخ' belongs to the company's drive test sentence only
        not_found = [p for p in not_found if normalize_arabic(p) not in normalize_arabic(cfg["drive_test"]["by_company"])]
    if golive is None:
        ordinals = apply_text_ordinals(find_text_ordinals(doc, target_idx=target_idx))
    _ensure_parent(output_path)
    doc.save(output_path)
    if not periods:
        warnings.append(f"No '{cfg['period_start']} D/M/Y حتى D/M/Y' period found - no years were changed")
    if not report_date:
        warnings.append(f"Phrase not found, today's date was NOT added: «{cfg['report_date_phrase']} D/M/Y»")
    warnings += [f"Phrase not found, nothing highlighted: «{p}»" for p in not_found]
    if not ordinals and not golive:
        warnings.append("No year ordinal (السنة الثانية ...) was changed inside the text")
    if delivery is None and highlighted:
        warnings.append("No email with this year's KPIs found - the dates the company sent its reports were "
                        "NOT filled (left highlighted), please fill them in")
    return {"periods": periods, "report_date": report_date, "highlighted": highlighted, "ordinals": ordinals,
            "warnings": warnings, "delivery": delivery, "golive": golive,
            "dt_changes": dt_changes, "dt_notes": dt_notes}


def describe_final_result(res: dict) -> str:
    lines = [f"🆕 {describe_golive(res['golive'])}"] if res.get("golive") else []
    lines += [f"• {'Year text' if res.get('golive') else 'Years'}: {c}" for c in res["periods"]]
    lines += [f"• Report date (today): {c}" for c in res.get("report_date", [])]
    if res.get("delivery"):
        lines.append(f"• KPIs received (from the email thread): {describe_delivery(res['delivery'])}")
        lines += [f"• Date filled in: {c}" for c in res["highlighted"]]
    else:
        lines += [f"• Highlighted: {c}" for c in res["highlighted"]]
    lines += [f"• Ordinal: {c}" for c in res["ordinals"]]
    lines += [f"ℹ {n}" for n in res.get("dt_notes", [])]
    lines += [f"• Drive test sentence: {c}" for c in res.get("dt_changes", [])]
    lines += [f"⚠ {w}" for w in res["warnings"]]
    return "\n".join(lines)


# ==========================================
# OUTLOOK REPLY-ALL: MATCH THE REQUEST EMAIL & COLLECT DELIVERABLES
# ==========================================
_MAIL_PREFIX_RE = re.compile(r"^\s*(?:\[[^\]]*\]\s*|(?:re|fw|fwd|aw|wg|رد|اعاده توجيه|إعادة توجيه)\s*:\s*)", re.IGNORECASE)


def strip_mail_prefixes(subject: str) -> str:
    """'RE: FW: [External] name' -> 'name'."""
    while True:
        stripped = _MAIL_PREFIX_RE.sub("", subject, count=1)
        if stripped == subject:
            return subject.strip()
        subject = stripped


def _match_core(text: str):
    """
    Normalized text for subject <-> folder matching, plus its year ordinal index (or None).
    Removes RE:/FW:/[External] prefixes, 4-digit years, punctuation, ordinal words and 'سنة' words.
    """
    text = strip_project_tag(text)
    hit = find_ordinal(text)
    t = strip_mail_prefixes(normalize_arabic(text))
    t = re.sub(r"\b(?:19|20)\d{2}\b", " ", t)
    t = re.sub(r"[^\w\s]", " ", t)
    ordinal_cores = {_strip_al(normalize_arabic(o)) for o in config.PREVIOUS_REPORT["ordinals"]}
    words = [w for w in t.split() if w not in YEAR_WORDS_NORM and _strip_al(w) not in ordinal_cores]
    return " ".join(words), (hit[1] if hit else None)


def subject_similarity(folder_core: str, subject_core: str) -> float:
    if not folder_core or not subject_core:
        return 0.0
    if folder_core == subject_core:
        return 1.0
    score = difflib.SequenceMatcher(None, folder_core, subject_core).ratio()
    subject_words = set(subject_core.split())
    if all(w in subject_words for w in folder_core.split()):  # subject = folder name + extra words
        score = max(score, 0.9)
    return score


def find_request_email(folder_name: str, mails: list):
    """
    Picks the latest email whose subject matches the job-folder name.
    The year ordinal must agree: '(السنة الثالثة)' never matches '(السنة الثانية)'. If the folder has an
    ordinal but no email carries the same one, emails with no ordinal in the subject are used (with a note).
    Returns (mail or None, score, note or None, closest [(score, mail)]).
    """
    cfg = config.OUTLOOK
    folder_core, folder_ord = _match_core(folder_name)
    sender_filter = cfg.get("sender_filter", "").strip().lower()
    scored = []
    for m in mails:  # newest first
        if sender_filter and sender_filter not in f"{m['sender']} {m['sender_email']}".lower():
            continue
        core, ordinal = _match_core(m["subject"])
        scored.append((subject_similarity(folder_core, core), ordinal, m))

    closest = [(s, m) for s, _, m in sorted(scored, key=lambda x: -x[0])[:3]]
    passing = [x for x in scored if x[0] >= cfg["subject_fuzzy_cutoff"]]
    note = None
    if folder_ord is None:
        pool = passing
    else:
        pool = [x for x in passing if x[1] == folder_ord]
        if not pool:
            pool = [x for x in passing if x[1] is None]
            if pool:
                note = "No email has the same year ordinal in its subject - used one with no ordinal in the subject."
    if not pool:
        return None, 0.0, None, closest
    score, _, mail = pool[0]  # newest matching email
    return mail, score, note, closest


# ---------- The date the KPIs for a year arrived (from the email thread) ----------
_EN_ORDINAL_WORDS = ["first", "second", "third", "fourth", "fifth", "sixth", "seventh", "eighth", "ninth", "tenth"]
_EN_YEAR_RES = [
    re.compile(r"\b(\d{1,2})\s*(?:st|nd|rd|th)\s*(?:year|yr)\b"),                 # 2nd year
    re.compile(rf"\b({'|'.join(_EN_ORDINAL_WORDS)})\s+(?:year|yr)\b"),            # second year
    re.compile(r"\b(?:year|yr)\s*(?:no\.?|number|#)?\s*(\d{1,2})\b(?!\s*[/\-]\d)"),  # year 2
]


def mail_year_indexes(text: str) -> set:
    """Year indexes (0 = first year) mentioned in a line: '2nd year', 'second year', 'year 2', 'السنة الثانية'."""
    t = text.lower()
    found = set()
    for rx in _EN_YEAR_RES:
        for m in rx.finditer(t):
            v = m.group(1)
            n = _EN_ORDINAL_WORDS.index(v) + 1 if v in _EN_ORDINAL_WORDS else int(v)
            if 1 <= n <= len(config.PREVIOUS_REPORT["ordinals"]):
                found.add(n - 1)
    hit = find_ordinal(text)
    if hit:
        found.add(hit[1])
    return found


def _has_word(text: str, words: list) -> bool:
    return any(re.search(rf"(?<!\w){re.escape(w.lower())}", text) for w in words)


def _phrase_key(text: str) -> str:
    """Lower case, year ordinals -> '{year}', no punctuation: compares phrases whatever the year."""
    t = text.lower()
    for rx in _EN_YEAR_RES:
        t = rx.sub(" {year} ", t)
    t = re.sub(r"[^\w{}\s]", " ", t)
    return " ".join(t.split())


def classify_delivery_line(line: str):
    """
    Is this line 'here are the KPIs / DT for the Nth year'? Returns (year index, how) or None.
    how = 'phrase' (close to a configured example phrase) or 'keywords' (attached + KPIs/DT + a year).
    """
    cfg = config.OUTLOOK.get("kpi_delivery", {})
    low = line.lower()
    years = mail_year_indexes(line)
    if len(years) != 1:
        return None  # no year, or several (ambiguous)
    idx = next(iter(years))
    key = _phrase_key(line)
    for phrase in cfg.get("phrases", []):
        if difflib.SequenceMatcher(None, key, _phrase_key(phrase)).ratio() >= cfg.get("phrase_fuzzy_cutoff", 0.8):
            return idx, "phrase"
    if _has_word(low, cfg.get("attach_words", [])) and _has_word(low, cfg.get("data_words", [])):
        return idx, "keywords"
    return None


def _parse_sent(text: str):
    if not text:
        return None
    t = re.sub(r"\s+", " ", text.replace("‏", "").replace("‎", "")).strip()
    try:
        ts = pd.to_datetime(t, errors="coerce")
    except (ValueError, TypeError):
        ts = None
    return None if ts is None or pd.isna(ts) else ts.to_pydatetime()


def find_kpi_delivery_dates(folder_name: str, mails: list):
    """
    Looks through every email whose subject matches the job folder (all quoted replies inside them too)
    for the message that delivered the KPIs / DT of each year. Returns ({year idx: info}, notes) where
    info = {date, sender, line, how, others: [other dates found for the same year]}. The latest date wins.
    """
    cfg = config.OUTLOOK
    folder_core, _ = _match_core(folder_name)
    hits, notes, seen = {}, [], set()
    for m in mails:
        if subject_similarity(folder_core, _match_core(m["subject"])[0]) < cfg["subject_fuzzy_cutoff"]:
            continue
        try:
            body = m["item"].Body or ""
        except Exception:
            continue
        for i, msg in enumerate(outlook_mail.split_thread(body)):
            sent = m["received"] if i == 0 else _parse_sent(msg["sent_text"])
            for line in msg["text"].splitlines():
                line = line.strip()
                res = classify_delivery_line(line) if line else None
                if not res:
                    continue
                if sent is None:
                    notes.append(f"Found «{line[:80]}» but could not read its date «{msg['sent_text']}»")
                    continue
                key = (res[0], sent.date(), line.lower())
                if key in seen:  # the same message quoted again in a later email
                    continue
                seen.add(key)
                hits.setdefault(res[0], []).append({"date": sent.date(), "sender": msg["sender"] or m["sender"],
                                                    "line": line, "how": res[1]})
    out = {}
    for idx, found in hits.items():
        found.sort(key=lambda h: (h["how"] == "phrase", h["date"]), reverse=True)  # exact phrases first, latest
        best = dict(found[0])
        best["others"] = sorted({h["date"] for h in found if h["date"] != best["date"]})
        out[idx] = best
    return out, list(dict.fromkeys(notes))


def describe_delivery(info: dict) -> str:
    d = info["date"]
    how = "matched your example phrase" if info["how"] == "phrase" else "matched by keywords - please check"
    text = (f"{d.day}/{d.month}/{d.year} - email from {info['sender']}: «{info['line'][:90]}» ({how})")
    if info.get("others"):
        text += " | other dates for the same year: " + ", ".join(f"{o.day}/{o.month}/{o.year}" for o in info["others"])
    return text


def _newest(paths: list):
    return max(paths, key=os.path.getmtime) if paths else None


DELIVERABLE_LABELS = ("KPI report (.docx)", "Final report نهائى (.docx)", "EDITED .kmz", "Screenshot (.png)")


def deliverable_candidates(directory: str, png_name: str) -> dict:
    """{label: [paths]} of the 4 deliverables found in one folder."""
    if not os.path.isdir(directory):
        return {}
    stem = lambda p: os.path.splitext(os.path.basename(p))[0]
    edited = lambda p: re.search(r"[\s_\-]*edited\s*$", stem(p), re.IGNORECASE) is not None
    final_keys = {normalize_arabic(k) for k in [config.OUTLOOK["final_report_keyword"]] +
                  config.FINAL_REPORT.get("name_keywords", [])}
    paths = [os.path.join(directory, f) for f in os.listdir(directory)
             if not f.startswith("~$") and os.path.isfile(os.path.join(directory, f))]
    docx = [p for p in paths if p.lower().endswith(".docx") and edited(p)]
    finals = [p for p in docx if any(k in normalize_arabic(stem(p)) for k in final_keys)]
    reports = [p for p in docx if p not in finals and name_matches_keyword(
        os.path.basename(p), config.PREVIOUS_REPORT["name_keyword"], config.PREVIOUS_REPORT["name_fuzzy_cutoff"])]
    exact_png = [p for p in paths if os.path.basename(p) == png_name]
    return {"KPI report (.docx)": reports, "Final report نهائى (.docx)": finals,
            "EDITED .kmz": [p for p in paths if p.lower().endswith(".kmz") and edited(p)],
            "Screenshot (.png)": exact_png or [p for p in paths if p.lower().endswith(".png")]}


def find_year_deliverables(folder: str) -> list:
    """
    Multi-year jobs (2+ 'Edited - السنة X' folders): [(idx, year_dir, {label: path or None}, notes)], oldest first.
    Empty list for a normal single-year job.
    """
    years = year_folders(folder)
    if len(years) < 2:
        return []
    png_name = f"{job_base_name(folder)}.png"
    out = []
    for idx, d in years:
        cands, notes = deliverable_candidates(d, png_name), []
        found = {}
        for label in DELIVERABLE_LABELS:
            names = cands.get(label) or []
            found[label] = _newest(names)
            if len(names) > 1:
                notes.append(f"{len(names)} candidates for {label} - used the newest: {os.path.basename(found[label])}")
        out.append((idx, d, found, notes))
    return out


NO_DT_KMZ_LABEL = "KMZ as received (no drive test)"


def job_original_kmz(folder: str):
    """(the job's own .kmz - not an EDITED one - or None, note). Several: the oldest (the one from the email)."""
    try:
        kmz = [os.path.join(folder, f) for f in os.listdir(folder) if f.lower().endswith(".kmz")
               and not f.startswith("~$") and not re.search(r"[\s_\-]*edited\s*$", os.path.splitext(f)[0], re.I)]
    except OSError:
        return None, ""
    if not kmz:
        return None, ""
    best = min(kmz, key=os.path.getmtime)
    note = (f"{len(kmz)} .kmz files in the job folder - attached the oldest (as received): {os.path.basename(best)}"
            if len(kmz) > 1 else "")
    return best, note


def find_reply_attachments(folder: str, no_dt: bool = False):
    """
    The 4 deliverables in the job folder -> ({label: path or None}, notes).
    Report docx ('مؤشرات الجودة' + _EDITED), final docx ('نهائى' + _EDITED), '- EDITED.kmz', '<folder>.png'.
    No drive test: the job's own .kmz as it was received instead of the EDITED one, and no screenshot.
    """
    found, notes = _find_reply_deliverables(folder)
    if no_dt:
        found.pop("Screenshot (.png)", None)
        found.pop("EDITED .kmz", None)
        found[NO_DT_KMZ_LABEL], note = job_original_kmz(folder)
        notes = [n for n in notes if ".png" not in n and "kmz" not in n.lower()] + ([note] if note else [])
    return found, notes


def _find_reply_deliverables(folder: str):
    # Output folder: 'Edited - السنة X' matching the job folder's year if it has one, else the newest output folder
    outs = output_dirs(folder)
    job_hit = find_ordinal(os.path.basename(folder))
    same_year = [d for d in outs if job_hit and (find_ordinal(os.path.basename(d)) or (None, None))[1] == job_hit[1]]
    out = (same_year or outs or [output_dir(folder)])[0]
    png_name = f"{job_base_name(folder)}.png"

    # The 'Edited' sub-folder first; the job folder itself only for files missing there (older jobs)
    in_out, in_job = deliverable_candidates(out, png_name), deliverable_candidates(folder, png_name)
    found, notes = {}, []
    for label in DELIVERABLE_LABELS:
        names = in_out.get(label) or in_job.get(label) or []
        found[label] = _newest(names)
        if len(names) > 1:
            notes.append(f"{len(names)} candidates for {label} - attached the newest: {os.path.basename(found[label])}")
        if found[label] and not in_out.get(label) and os.path.isdir(out):
            notes.append(f"{label} not in '{os.path.basename(out)}' - attached the one from the job folder")
    if len(outs) > 1:
        notes.append(f"{len(outs)} output folders in the job folder - used '{os.path.basename(out)}'")
    png = found["Screenshot (.png)"]
    if png and os.path.basename(png) != png_name:
        notes.append(f"'{png_name}' not found - attached {os.path.basename(png)} instead")
    return found, notes


# ==========================================
# DOWNLOAD A NEW JOB FROM OUTLOOK (attachments -> <jobs_root>\<month>\<subject>)
# ==========================================
_YEAR_RE = r"\b((?:19|20)\d{2})\b"


def _date_column(xls, sheet: str, aliases: list):
    """Raw values of the first column matching one of the aliases (header in row 1 or 2), or None."""
    for header in (0, 1):
        try:
            df = pd.read_excel(xls, sheet_name=sheet, header=header)
        except Exception:
            return None
        cols = [str(c) for c in df.columns]
        hit = _match_exact(aliases, cols) or _match_fuzzy(aliases, cols, 0.8)
        if hit:
            values = df.iloc[:, hit[0]].dropna()
            return values if not values.empty else None
    return None


def _date_summary(values, pick: str):
    """
    (year_str, date) from a date column. Text dates are read month-first, like Excel's own text dates
    ('9/17/2026', '8/25/2024 12:00:00 AM'). pick: 'mode' = most common day (drive test), 'max' = latest (weekly).
    """
    if values is None:
        return None, None, None
    try:
        dates = pd.to_datetime(values, errors="coerce", format="mixed").dropna()
    except (ValueError, TypeError):
        dates = pd.Series(dtype="datetime64[ns]")
    if not dates.empty:
        days = dates.dt.normalize()
        day = days.max() if pick == "max" else days.mode().iloc[0]
        return str(day.year), day, days.min()
    years = values.astype(str).str.extract(_YEAR_RE, expand=False).dropna()  # unparseable: years only
    if years.empty:
        return None, None, None
    return (max(years) if pick == "max" else years.value_counts().index[0]), None, None


def excel_details(path: str) -> dict:
    """
    Classifies an Excel file and reads its dates from inside it: {kind, year, date, start}.
    kind 'dt' / 'weekly' / None. DT: date = drive-test day (most common date). Weekly: date = latest week,
    start = first week (DATE_ID). Other: most common date of any 'date' column. Values may be None.
    """
    out = {"kind": None, "year": None, "date": None, "start": None}
    try:
        xls = excel_file(path)
    except Exception:
        return out
    if score_dt_candidate(path) > 0:
        sheet = _find_sheet_strict(xls.sheet_names, sheet_names_for("DT_CONFIG", "rx_2g")) or xls.sheet_names[0]
        kind, values, pick = "dt", _date_column(xls, sheet, config.GOOGLE_EARTH["columns"]["gps_date"]), "mode"
    else:
        weekly_sheet, cfg = None, None
        for t in config.TEMPLATES.values():  # any report type's Weekly sheet (2G-3G: '2G-3G Data', 2G-4G: '2G-3G')
            weekly_sheet = _find_sheet_strict(xls.sheet_names, sheet_names_for(t["weekly"], "sheet_name"))
            if weekly_sheet:
                cfg = getattr(config, t["weekly"])
                break
        if weekly_sheet:
            kind, values, pick = "weekly", _date_column(xls, weekly_sheet, cfg["date_col"]), "max"
        else:
            kind, values, pick = None, None, "mode"
            for sheet in xls.sheet_names:
                values = _date_column(xls, sheet, ["Date", "DATE_ID", "Timestamp"])
                if values is not None:
                    break
    out["kind"] = kind
    out["year"], out["date"], out["start"] = _date_summary(values, pick)
    return out


def excel_info(path: str):
    """(kind, year, date) - see excel_details."""
    d = excel_details(path)
    return d["kind"], d["year"], d["date"]


def excel_date_tag(d: dict):
    """
    Tag added to an Excel name that has no year ordinal: DT -> '6-5-2026' (drive-test day),
    Weekly -> '2024-2025' (years of its first and last week). None if the dates are unknown.
    """
    if d.get("kind") == "weekly" and d.get("date") is not None:
        start = d.get("start") if d.get("start") is not None else d["date"]
        return f"{start.year}-{d['date'].year}" if start.year != d["date"].year else str(start.year)
    if d.get("date") is not None:
        return f"{d['date'].day}-{d['date'].month}-{d['date'].year}"
    return None


def subject_key(subject: str) -> str:
    """Grouping key: subject without RE:/FW:, Arabic-normalized, punctuation-free (keeps the year ordinal)."""
    core = strip_mail_prefixes(normalize_arabic(strip_project_tag(subject)))
    return re.sub(r"[^\w]+", " ", core).strip()


_PROJECT_TAG_RX = re.compile(r"\s*\[[^\[\]]*\]\s*$")


def strip_project_tag(name: str) -> str:
    """Job folder name without the USO project at its end: 'قريه الزيات [اسبقية 4]' -> 'قريه الزيات'."""
    return _PROJECT_TAG_RX.sub("", name or "")


def job_base_name(folder: str) -> str:
    """The job folder's name without the USO project tag (used for the .png / .txt names)."""
    return strip_project_tag(os.path.basename(os.path.normpath(folder)))


def project_folder_name(name: str, project: str) -> str:
    """Job folder name with the USO project (USO 'folder_format'): 'قريه الزيات' -> 'قريه الزيات [اسبقية 4]'."""
    fmt = config.USO.get("folder_format", "")
    if not fmt or not project:
        return name
    name = fmt.replace("{name}", strip_project_tag(name)).replace("{project}", project.strip())
    return re.sub(r"\s+", " ", re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", name)).strip(" .")


def tag_job_folder(folder: str, project: str):
    """
    Renames an EXISTING job folder to include its project. Returns (folder, problem or '').
    OneDrive briefly locks a folder whose files it is uploading, so the rename is retried for a few seconds.
    """
    import gc
    import time
    name = project_folder_name(os.path.basename(os.path.normpath(folder)), project)
    if name == os.path.basename(os.path.normpath(folder)):
        return folder, ""
    new = os.path.join(os.path.dirname(os.path.normpath(folder)), name)
    if os.path.exists(new):
        return folder, f"a folder named '{name}' already exists"
    gc.collect()  # closes Excel files this app read and no longer uses
    for attempt in range(8):
        try:
            os.rename(folder, new)
            return new, ""
        except OSError as e:
            if attempt == 7:
                return folder, (f"Windows / OneDrive is still using the folder ({e.strerror}) - "
                                f"rename it to '{name}' later yourself")
            time.sleep(1)
    return folder, ""


def safe_folder_name(subject: str) -> str:
    """Email subject -> valid Windows folder name ('/' and other forbidden characters become '-')."""
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", strip_mail_prefixes(subject))
    name = re.sub(r"\s+", " ", name).strip(" .-")
    return name[:100].rstrip(" .") or "New Job"


def jobs_month_folder(today=None) -> str:
    """<jobs_root>\\<month number>, e.g. Gawda\\11 in November, Gawda\\12 in December."""
    today = today or datetime.date.today()
    return os.path.join(config.DOWNLOAD["jobs_root"], str(today.month))


def find_existing_job_folder(subject: str):
    """An existing job folder (in any month folder) whose name matches the subject, else None."""
    key, root = subject_key(subject), config.DOWNLOAD["jobs_root"]
    if not os.path.isdir(root):
        return None
    for month in os.listdir(root):
        month_dir = os.path.join(root, month)
        if not os.path.isdir(month_dir):
            continue
        for job in os.listdir(month_dir):
            if os.path.isdir(os.path.join(month_dir, job)) and subject_key(job) == key:
                return os.path.join(month_dir, job)
    return None


def list_mail_jobs(mails: list) -> list:
    """
    Groups emails with attachments by subject (RE:/FW: ignored). Newest group first.
    Each job: {key, folder_name, mails (newest first), files [names], existing}.
    """
    jobs = {}
    for m in mails:  # newest first
        atts = outlook_mail.real_attachments(m["item"])
        if not atts:
            continue
        key = subject_key(m["subject"])
        job = jobs.setdefault(key, {"key": key, "folder_name": safe_folder_name(m["subject"]),
                                    "subject": m["subject"].strip(), "mails": [], "files": []})
        job["mails"].append(m)
        job["files"] += [a.FileName for a in atts]
    out = list(jobs.values())[: config.DOWNLOAD["max_jobs_listed"]]
    for job in out:
        job["existing"] = find_existing_job_folder(job["subject"])
    return out


def _sha1(path: str) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def content_fingerprint(path: str):
    """
    Hash of what a file CONTAINS, so the same report re-saved / re-sent with different bytes still counts as
    a duplicate: Excel = every sheet's cell values, Word = all text + embedded images. Other files / errors: None.
    """
    ext = os.path.splitext(path)[1].lower()
    h = hashlib.sha1()
    try:
        if ext in (".xlsx", ".xls", ".xlsm"):
            sheets = pd.read_excel(excel_file(path), sheet_name=None, header=None)
            for name in sorted(sheets):
                h.update(name.encode("utf-8"))
                h.update(sheets[name].to_csv(index=False, header=False).encode("utf-8"))
        elif ext == ".docx":
            doc = Document(path)
            h.update("".join(doc.element.body.itertext()).encode("utf-8"))
            blobs = sorted(hashlib.sha1(p.blob).hexdigest() for p in doc.part.package.parts
                           if p.partname.startswith("/word/media/"))
            h.update("|".join(blobs).encode("utf-8"))
        else:
            return None
    except Exception:
        return None
    return h.hexdigest()


def _content_key(c: dict):
    return ("c", os.path.splitext(c["name"])[1].lower(), c["fp"]) if c.get("fp") else None


def download_job(job: dict, progress=None, project_for=None) -> dict:
    """
    Saves the job's attachments (from every email with that subject) into its job folder:
    an existing folder with the same name, else <jobs_root>\\<month>\\<subject>.
    - duplicates (same bytes, or same content inside: Excel cell values / Word text + images) are saved once,
      from the newest email, and reported
    - files already in the folder are never overwritten (only missing ones are added)
    - Excel files with no year ordinal in their name get their dates added: DT '(6-5-2026)', Weekly '(2024-2025)'
    - if names still clash (same name, different content - in the emails or vs. a file already in the folder),
      those files get the email date added, last resort (1), (2)...
    Returns {folder, created, saved, skipped, duplicates: [(name, email_time, same_as)], renamed: [(old, new)],
             dated: [(old, new)], docx: [unique .docx names], excel: {name: (kind, year, date)},
             newest: {'dt'/'weekly': path}, project}.
    project_for([(name, path)]) -> USO project or None: called once the attachments are downloaded, so a NEW
    folder is created with its final name '<subject> [<project>]' (renaming it afterwards is blocked while
    OneDrive uploads the new files).
    """
    folder, created, project = job["existing"], False, None
    tmp = tempfile.mkdtemp(prefix="kpi_dl_")
    try:
        # 1. Download everything to a temp folder (short paths), newest email first
        collected = []
        for i, m in enumerate(job["mails"]):
            for j, att in enumerate(outlook_mail.real_attachments(m["item"])):
                name = att.FileName
                if progress:
                    progress(f"Downloading {name} ...")
                tmp_path = os.path.join(tmp, f"{i}_{j}{os.path.splitext(name)[1]}")
                att.SaveAsFile(tmp_path)
                collected.append({"name": name, "orig": name, "tmp": tmp_path, "sha1": _sha1(tmp_path),
                                  "received": m["received"], "order": len(collected)})

        # 2. Read each file: content fingerprint + (Excel) kind and date inside
        for c in collected:
            if progress:
                progress(f"Checking {c['name']} ...")
            c["fp"] = content_fingerprint(c["tmp"])
            if os.path.splitext(c["name"])[1].lower() in (".xlsx", ".xls", ".xlsm"):
                d = excel_details(c["tmp"])
                c["kind"], c["year"], c["date"], c["start"] = d["kind"], d["year"], d["date"], d["start"]
                c["tag"] = excel_date_tag(d)

        # 2b. The job folder: the existing one, else <month>\<subject> [<USO project>]
        if project_for:
            project = project_for([(c["name"], c["tmp"]) for c in collected] + folder_files(folder))
        if not folder:
            name = project_folder_name(job["folder_name"], project) if project else job["folder_name"]
            folder = os.path.join(jobs_month_folder(), name)
        created = not os.path.isdir(folder)
        os.makedirs(folder, exist_ok=True)

        # 3. Drop real duplicates (the newest email's copy is kept)
        unique, duplicates, seen = [], [], {}
        for c in collected:
            keys = [k for k in (("b", c["sha1"]), _content_key(c)) if k]
            first = next((seen[k] for k in keys if k in seen), None)
            if first is not None:
                duplicates.append((c["orig"], c["received"], first["orig"]))
                continue
            for k in keys:
                seen[k] = c
            unique.append(c)

        # 4. Already in the job folder (same bytes or same content) -> skipped, never overwritten
        in_folder = {f.lower(): os.path.join(folder, f) for f in os.listdir(folder)
                     if os.path.isfile(os.path.join(folder, f)) and not f.startswith("~$")}
        folder_keys = {("b", _sha1(p)): p for p in in_folder.values()}  # key -> path of the file in the folder
        skipped, new = [], []
        for c in unique:
            c["path"] = folder_keys.get(("b", c["sha1"]))
            (skipped if c["path"] else new).append(c)
        if any(c["fp"] for c in new):  # content check only when needed (reading files is slow)
            if progress:
                progress("Comparing with the files already in the folder ...")
            for p in in_folder.values():
                fp = content_fingerprint(p)
                if fp:
                    folder_keys[("c", os.path.splitext(p)[1].lower(), fp)] = p
            for c in new:
                c["path"] = folder_keys.get(_content_key(c))
            skipped += [c for c in new if c["path"]]
            new = [c for c in new if not c["path"]]

        # 5a. Excel files with no year ordinal in their name get their dates: '(6-5-2026)' / '(2024-2025)'
        dated = []
        for c in new:
            stem, ext = os.path.splitext(c["name"])
            if c.get("tag") and not find_ordinal(stem) and f"({c['tag']})" not in stem:
                c["name"] = f"{stem.rstrip()} ({c['tag']}){ext}"
                dated.append(c)

        # 5b. Still the same name but different content: add the date from inside each file to its name
        renamed, groups = [], {}
        for c in new:
            groups.setdefault(c["name"].lower(), []).append(c)
        for low, same in groups.items():
            if len(same) < 2 and low not in in_folder:
                continue  # name is unique - kept exactly as sent
            tags = [c.get("tag") if f"({c.get('tag')})" not in c["name"] else None for c in same]
            if None in tags or len(set(tags)) < len(tags):
                tags = [f"email {c['received']:%d-%m-%Y}" for c in same]
                if len(set(tags)) < len(tags):
                    tags = [str(n) for n in range(1, len(same) + 1)]
            for c, tag in zip(same, tags):
                stem, ext = os.path.splitext(c["name"])
                base, name, n = f"{stem.rstrip()} ({tag})", f"{stem.rstrip()} ({tag}){ext}", 2
                while name.lower() in in_folder:
                    name, n = f"{base} ({n}){ext}", n + 1
                c["name"] = name
                renamed.append((c["orig"], name))
                c["clash"] = True
        dated = [(c["orig"], c["name"]) for c in dated if not c.get("clash")]

        # 6. Copy into the job folder
        for c in new:
            c["path"] = os.path.join(folder, c["name"])
            shutil.copyfile(c["tmp"], c["path"])
        saved = [c["name"] for c in new]
        skipped = [c["orig"] for c in skipped]

        # Excel info for every file of this job now in the folder (newly saved or already there)
        excel = {os.path.basename(c["path"]): (c["kind"], c["year"], c["date"]) for c in unique if "kind" in c}
        docx = [c["orig"] for c in unique if c["orig"].lower().endswith(".docx")]

        # 7. File to auto-load per kind: the latest date inside (whatever email it came in); tie -> newest email
        newest = {}
        for kind in ("dt", "weekly"):
            present = [c for c in unique if c.get("kind") == kind and os.path.exists(c["path"])]
            if present:
                best = max(present, key=lambda c: (c["date"] or pd.Timestamp.min, -c["order"]))
                newest[kind] = best["path"]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return {"folder": folder, "created": created, "saved": saved, "skipped": skipped, "duplicates": duplicates,
            "renamed": renamed, "dated": dated, "docx": docx, "excel": excel, "newest": newest, "project": project}


# ==========================================
# USO PROJECT LOOKUP: which project (المشروع) a job's area / village / road belongs to
# ==========================================
LEARNED_PROJECTS_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "learned_projects.json")
_USO_CACHE = {}


def uso_files() -> list:
    """USO workbooks in the USO folder, newest first (date in the name 'USO d-m-yyyy', then last modified)."""
    folder = config.USO["folder"]
    try:
        names = os.listdir(folder)
    except OSError:
        return []
    found = []
    for n in names:
        p = os.path.join(folder, n)
        if (n.startswith("~$") or not n.lower().endswith((".xlsx", ".xlsm"))
                or not re.match(config.USO["name_regex"], n, re.I) or not os.path.isfile(p)):
            continue
        m = re.search(r"(\d{1,2})-(\d{1,2})-(\d{4})", n)
        try:
            day = datetime.date(int(m[3]), int(m[2]), int(m[1])) if m else datetime.date.min
        except ValueError:
            day = datetime.date.min
        try:
            mtime = os.path.getmtime(p)
        except OSError:
            mtime = 0
        found.append((day, mtime, p))
    return [p for _, _, p in sorted(found, reverse=True)]


def _site_code(token: str):
    """Normalized site code ('00A9917' -> 'A9917'), or None if the token doesn't look like one."""
    t = str(token).strip().upper().lstrip("0")
    if len(t) >= 4 and re.fullmatch(r"[A-Z0-9]+", t) and re.search(r"[A-Z]", t) and re.search(r"\d", t):
        return t
    return None


def _codes_in_text(text: str) -> set:
    return {c for c in (_site_code(t) for t in re.findall(r"[A-Za-z0-9]+", text or "")) if c}


def _header_index(header: list, names: list) -> list:
    wanted = {normalize_arabic(n) for n in names}
    return [i for i, h in enumerate(header) if h is not None and normalize_arabic(str(h)) in wanted]


def read_uso(path: str) -> list:
    """Rows of a USO workbook: [{project, village, governorate, codes, sheet, live}] from every sheet with the columns."""
    import openpyxl
    try:
        with open(path, "rb") as f:
            data = f.read()
    except PermissionError:
        data = _read_shared(path)  # open in Excel
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    cfg, rows = config.USO, []
    for ws in wb.worksheets:
        table = [list(r) for r in ws.iter_rows(values_only=True)]
        head_at, cols = None, None
        for i, r in enumerate(table[:10]):
            proj, vill = _header_index(r, cfg["project_headers"]), _header_index(r, cfg["village_headers"])
            if proj and vill:
                head_at = i
                cols = {"project": proj[0], "village": vill[0],
                        "gov": (_header_index(r, cfg["governorate_headers"]) or [None])[0],
                        "codes": _header_index(r, cfg["code_headers"])}
                break
        if cols is None:  # no header row: project in column A, village in column F (visible sheets only)
            if ws.sheet_state != "visible":
                continue
            fb = cfg["fallback_columns"]
            head_at, cols = -1, {"project": fb["project"] - 1, "village": fb["village"] - 1, "gov": None, "codes": []}
        live = any(w in ws.title for w in cfg["live_sheet_words"])
        for r in table[head_at + 1:]:
            def cell(i):
                return r[i] if i is not None and i < len(r) and r[i] is not None else None
            project, village = cell(cols["project"]), cell(cols["village"])
            if not project or not village or not str(project).strip() or not str(village).strip():
                continue
            codes = set()
            for i in cols["codes"]:
                for part in re.split(r"[\s,/]+", str(cell(i) or "")):
                    code = _site_code(part.split("-")[-1])  # unified code 'V33M-00A9917' -> 'A9917'
                    if code:
                        codes.add(code)
            rows.append({"project": str(project).strip(), "village": re.sub(r"\s+", " ", str(village)).strip(),
                         "governorate": str(cell(cols["gov"]) or "").strip(), "codes": codes,
                         "sheet": ws.title, "live": live})
    wb.close()
    return rows


def load_uso():
    """(rows, path, problems): the newest USO workbook that opens and has rows; older ones are the fallback."""
    problems = []
    for path in uso_files():
        try:
            key = (path, os.path.getmtime(path), os.path.getsize(path))
            if key not in _USO_CACHE:
                _USO_CACHE.clear()
                _USO_CACHE[key] = read_uso(path)
            rows = _USO_CACHE[key]
            if rows:
                return rows, path, problems
            problems.append(f"{os.path.basename(path)}: no project / village columns found")
        except Exception as e:
            problems.append(f"{os.path.basename(path)}: {e}")
    if not problems:
        problems.append(f"No 'USO ….xlsx' file in {config.USO['folder']}")
    return [], None, problems


def area_words(text: str) -> list:
    """Words that name the place: Arabic only, normalized, without 'ال' and words like طريق / قرية / تقرير."""
    cfg = config.USO
    skip = set(cfg["descriptor_words"]) | set(cfg["noise_words"])
    out = []
    for w in re.findall(r"[ء-ي]+", normalize_arabic(text or "")):
        w = _strip_al(w)
        if w in skip or (len(w) > 3 and w[0] in "بول" and _strip_al(w[1:]) in cfg["descriptor_words"]):
            continue  # بقرية / بطريق / وقرية / لقرية
        if len(w) >= 2:
            out.append(w)
    return out


def _words_equal(a: str, b: str) -> bool:
    return a == b or (min(len(a), len(b)) >= 5 and difflib.SequenceMatcher(None, a, b).ratio() >= 0.8)


def name_score(query: list, target: list) -> float:
    """0..1 similarity of two area-word lists. Every word of one name inside the other (2+ words) counts as 0.85."""
    if not query or not target:
        return 0.0
    left, matched = list(target), 0
    for q in query:
        hit = next((t for t in left if _words_equal(q, t)), None)
        if hit is not None:
            left.remove(hit)
            matched += 1
    score = 2 * matched / (len(query) + len(target))
    if matched == min(len(query), len(target)) >= 2:
        score = max(score, 0.85)
    return score


def _row_names(village: str) -> list:
    """A village cell can list several places (one per line / '/' / '،')."""
    parts = [village] + [p for p in re.split(r"[\n/،,]+", village) if p.strip()]
    return [w for w in (area_words(p) for p in parts) if w]


def folder_files(folder: str) -> list:
    """[(name, path)] of the files in a folder (none if it doesn't exist)."""
    try:
        return [(f, os.path.join(folder, f)) for f in os.listdir(folder)
                if os.path.isfile(os.path.join(folder, f)) and not f.startswith("~$")]
    except (OSError, TypeError):
        return []


def _job_texts(folder, subject: str = "", files=None):
    """
    (names to compare, all text to search for site codes / governorates) of a job:
    its folder's files, or files = [(name, path)] (e.g. attachments not saved in the job folder yet).
    """
    base = job_base_name(folder) if folder else ""
    names, text = [subject, base], [subject, base]
    for f, p in (folder_files(folder) if files is None else files):
        stem, ext = os.path.splitext(f)
        names.append(re.sub(r"\(.*?\)", " ", stem))
        text.append(stem)
        try:
            if ext.lower() in (".xlsx", ".xls", ".xlsm"):  # DT dashboard: 'Threshold (A9917 - الزيات )'
                with excel_file(p) as xls:  # closed right away (an open file blocks renaming the folder)
                    top = pd.read_excel(xls, sheet_name=0, header=None, nrows=15)
                text.append(" ".join(str(v) for v in top.values.ravel() if pd.notna(v)))
            elif ext.lower() == ".docx":
                text.append("".join(Document(p).element.body.itertext()))
        except Exception:
            pass
    return [n for n in dict.fromkeys(names) if n and n.strip()], "\n".join(text)


def _project_key(project: str) -> str:
    return re.sub(r"\s+", " ", normalize_arabic(project))


def uso_candidates(rows: list, names: list, text: str = "") -> list:
    """Scored places [{project, village, governorate, sheet, live, codes, score, rank}], best first (one per place)."""
    queries = [w for w in (area_words(n) for n in names) if w]
    text_norm = normalize_arabic(text)
    places = {}
    for r in rows:
        score = max((name_score(q, t) for q in queries for t in _row_names(r["village"])), default=0.0)
        key = (_project_key(r["project"]), normalize_arabic(r["governorate"]), normalize_arabic(r["village"]))
        p = places.setdefault(key, dict(r, codes=set(), score=score))
        p["codes"] |= r["codes"]
        p["live"] = p["live"] or r["live"]
    out = []
    for p in places.values():
        gov = normalize_arabic(p["governorate"])
        bonus = (0.03 if p["live"] else 0) + (0.05 if gov and len(gov) > 2 and gov in text_norm else 0)
        out.append(dict(p, rank=p["score"] + bonus))
    return sorted(out, key=lambda p: -p["rank"])


def _load_learned_projects() -> dict:
    try:
        with open(LEARNED_PROJECTS_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def learn_project(job_name: str, place: dict) -> bool:
    """Remembers the user's choice for a job (by its Arabic-normalized name) in learned_projects.json."""
    data = _load_learned_projects()
    data[subject_key(job_name)] = {k: place.get(k, "") for k in ("project", "village", "governorate")}
    try:
        with open(LEARNED_PROJECTS_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        return True
    except OSError:
        return False


def find_project(folder, subject: str = "", files=None) -> dict:
    """
    Which USO project the job belongs to. Tries, in order:
      1. a choice you made before for this job name (learned_projects.json)
      2. a site code from the USO sheet in a file name / the DT dashboard (e.g. 'A9917_ الزيات.xlsx')
      3. the area name, Arabic-normalized word by word ('طريق الخروبة - الروضة' = 'الخروبة - الروضه');
         ties go to the 'تم التشغيل' sheet and to the governorate named in the reports
    Returns {status: 'found' / 'ambiguous' / 'not_found' / 'error', place, how, candidates, names, uso, problems}.
    """
    job_name = subject or (job_base_name(folder) if folder else "")
    rows, uso, problems = load_uso()
    res = {"status": "error", "place": None, "how": "", "candidates": [], "names": [], "uso": uso,
           "problems": problems, "job_name": job_name}
    if not rows:
        return res
    names, text = _job_texts(folder, subject, files)
    res["names"] = names
    cands = uso_candidates(rows, names, text)

    learned = _load_learned_projects().get(subject_key(job_name))
    if learned:
        pk = _project_key(learned.get("project", ""))
        same = [c for c in cands if _project_key(c["project"]) == pk
                and normalize_arabic(c["village"]) == normalize_arabic(learned.get("village", ""))]
        res.update(status="found", how="your earlier choice", place=same[0] if same else dict(learned, sheet="", codes=set()))
        return res

    codes = _codes_in_text(text)
    by_code = [c for c in cands if c["codes"] & codes]
    if by_code:
        projects = {_project_key(c["project"]) for c in by_code}
        if len(projects) == 1:
            best = by_code[0]
            res.update(status="found", place=best, how="site code " + ", ".join(sorted(best["codes"] & codes)))
            return res
        res.update(status="ambiguous", candidates=by_code, how="site codes of different projects")
        return res

    good = [c for c in cands if c["score"] >= config.USO["min_score"]]
    if not good:
        res.update(status="not_found", candidates=[c for c in cands[:15] if c["score"] > 0])
        return res
    best = good[0]
    rivals = [c for c in good if c["rank"] >= best["rank"] - config.USO["tie_margin"]
              and _project_key(c["project"]) != _project_key(best["project"])]
    if rivals:
        res.update(status="ambiguous", candidates=good[:15], how="same name in different projects")
        return res
    res.update(status="found", place=best, how=f"name match {best['score']:.0%}")
    return res


def describe_place(place: dict) -> str:
    gov = f" ({place['governorate']})" if place.get("governorate") else ""
    sheet = f"  [sheet: {place['sheet']}]" if place.get("sheet") else ""
    return f"{place['project']}  —  {place['village']}{gov}{sheet}"


def check_job_folder(folder: str) -> list:
    """Checklist of the expected inputs in a job folder: [(ok, text)]."""
    excel = [os.path.join(folder, f) for f in os.listdir(folder)
             if f.lower().endswith((".xlsx", ".xls", ".xlsm")) and not f.startswith("~$")]
    kinds = {p: excel_info(p)[0] for p in excel}
    dts = [p for p, k in kinds.items() if k == "dt"]
    weeklies = [p for p, k in kinds.items() if k == "weekly"]
    kmz = google_earth.find_source_kmz(folder)
    report, _, _ = find_previous_report(folder)
    final, _, final_reason = find_final_report(folder)
    names = lambda ps: ", ".join(os.path.basename(p) for p in ps)
    return [
        (bool(dts), f"Drive Test Excel: {names(dts)}" if dts else "Drive Test Excel: NOT found"),
        (bool(weeklies), f"Weekly OSS Excel: {names(weeklies)}" if weeklies else "Weekly OSS Excel: NOT found"),
        (bool(kmz), f"KMZ: {names(kmz)}" if kmz else "KMZ: NOT found"),
        (bool(report), f"KPI report (مؤشرات الجودة): {os.path.basename(report)}" if report
         else "KPI report (مؤشرات الجودة): NOT found"),
        (bool(final), f"Final report (نهائى): {os.path.basename(final)}" if final
         else f"Final report (نهائى): NOT found ({final_reason})"),
    ]


# ==========================================
# MULTI-YEAR JOBS: which report years can be made from the files in a job folder, then make them in a chain
# ==========================================
def _d(ts) -> str:
    return f"{ts.day}/{ts.month}/{ts.year}" if ts is not None else "?"


def plan_job_years(folder: str) -> dict:
    """
    Works out which report years can be made from the files in a job folder:
    - last year's reports (KPI 'مؤشرات الجودة' + final 'نهائي') give the starting year (name, else text)
    - Drive Test files (sorted by drive-test day) and Weekly files (sorted by last week) are paired in order:
      oldest pair -> next year, the following pair -> the year after ...
    Returns {folder, kpi, final, kmz, base_idx, years: [{idx, dt, weekly, dt_date, wk_start, wk_end}],
             warnings: [...], error: str or None}.
    """
    ordinals = config.PREVIOUS_REPORT["ordinals"]
    plan = {"folder": folder, "kpi": None, "final": None, "kmz": None, "base_idx": None,
            "years": [], "warnings": [], "error": None}
    warn = plan["warnings"].append

    kpi, _, _ = find_previous_report(folder)
    final, _, final_reason = find_final_report(folder)
    plan["kpi"], plan["final"] = kpi, final
    if not kpi and not final:
        plan["error"] = "No last-year report (مؤشرات الجودة / نهائي) found in the job folder."
        return plan
    idx_k = report_ordinal(kpi)[0] if kpi else None
    idx_f = report_ordinal(final)[0] if final else None
    if idx_k is not None and idx_f is not None and idx_k != idx_f:
        plan["error"] = (f"Last year's reports disagree on the year: KPI report = {year_label(idx_k)}, "
                         f"final report = {year_label(idx_f)}. Fix the file name / text first.")
        return plan
    base = idx_k if idx_k is not None else idx_f
    if base is None:
        plan["error"] = ("No year (السنة الأولى ...) found in last year's reports (name or text), "
                         "and no go-live date in the final report.")
        return plan
    plan["base_idx"] = base
    plan["golive"] = golive_info(final) if final else None
    if not kpi:
        warn("KPI report (مؤشرات الجودة) not found - only the final report will be made.")
    if not final:
        warn(f"Final report (نهائي) not found ({final_reason}) - only the KPI report will be made.")

    kmz = google_earth.find_source_kmz(folder)
    if len(kmz) == 1:
        plan["kmz"] = kmz[0]
    else:
        warn("No .kmz in the job folder - no maps will be made." if not kmz else
             f"{len(kmz)} .kmz files in the job folder ({', '.join(os.path.basename(k) for k in kmz)}) - "
             "no maps will be made (use Step 4 for each year).")

    dts, weeklies = [], []
    for f in sorted(os.listdir(folder)):
        p = os.path.join(folder, f)
        if not (os.path.isfile(p) and f.lower().endswith((".xlsx", ".xls", ".xlsm")) and not f.startswith("~$")):
            continue
        d = excel_details(p)
        d["path"] = p
        if d["kind"] in ("dt", "weekly") and d["date"] is None:
            warn(f"No dates could be read inside {f} - not used.")
        elif d["kind"] == "dt":
            dts.append(d)
        elif d["kind"] == "weekly":
            weeklies.append(d)
    dts.sort(key=lambda d: d["date"])
    weeklies.sort(key=lambda d: d["date"])

    n = min(len(dts), len(weeklies))
    for extra in dts[n:] + weeklies[n:]:
        kind = "Drive Test" if extra["kind"] == "dt" else "Weekly"
        other = "Weekly" if extra["kind"] == "dt" else "Drive Test"
        warn(f"{kind} file {os.path.basename(extra['path'])} has no matching {other} file - not used.")
    for i in range(n):
        idx = base + 1 + i
        if idx >= len(ordinals):
            warn(f"Year after {ordinals[-1]} is not supported - stopped at {ordinals[-1]}.")
            break
        dt, wk = dts[i], weeklies[i]
        if wk["start"] is not None and dt["date"] < wk["start"]:
            warn(f"{ordinals[idx]}: Drive Test {_d(dt['date'])} is before its Weekly data starts "
                 f"({_d(wk['start'])}) - please check.")
        if plan.get("golive") and wk["start"] is not None:  # first-year job: the Weekly data shows which year it is
            by_data = max(0, round((wk["start"].date() - plan["golive"]).days / 365.25))
            if by_data != idx:
                warn(f"{ordinals[idx]}: the Weekly data starts {_d(wk['start'])}, about {by_data} year(s) after the "
                     f"go-live day {_d(plan['golive'])} - that looks like السنة {ordinals[min(by_data, len(ordinals) - 1)]}"
                     f". Choose the year manually if needed.")
        existing = output_dir(folder, ordinal_idx=idx)
        if os.path.isdir(existing) and any(f.lower().endswith(".docx") for f in os.listdir(existing)):
            warn(f"'{os.path.basename(existing)}' already has reports - they will be overwritten.")
        plan["years"].append({"idx": idx, "dt": dt["path"], "weekly": wk["path"], "dt_date": dt["date"],
                              "wk_start": wk["start"], "wk_end": wk["date"]})
    if not plan["years"]:
        plan["error"] = (f"No complete pair of new Excel files: {len(dts)} Drive Test file(s), "
                         f"{len(weeklies)} new Weekly file(s).")
    return plan


def describe_plan(plan: dict) -> str:
    ordinals = config.PREVIOUS_REPORT["ordinals"]
    lines = []
    if plan.get("golive"):
        g = plan["golive"]
        lines.append(f"🆕 First-year job: the final report has no year yet - went live on {_d(g)}")
        lines.append(f"Last year's reports: {year_label(plan['base_idx'])}")
    elif plan["base_idx"] is not None:
        lines.append(f"Last year's reports: {ordinals[plan['base_idx']]}")
        for label, p in (("KPI", plan["kpi"]), ("Final", plan["final"]), ("KMZ", plan["kmz"])):
            if p:
                lines.append(f"   • {label}: {os.path.basename(p)}")
    for y in plan["years"]:
        lines.append(f"\n→ السنة {ordinals[y['idx']]}   (folder '{os.path.basename(output_dir(plan['folder'], ordinal_idx=y['idx']))}')")
        lines.append(f"   • Drive Test ({_d(y['dt_date'])}): {os.path.basename(y['dt'])}")
        lines.append(f"   • Weekly ({_d(y['wk_start'])} → {_d(y['wk_end'])}): {os.path.basename(y['weekly'])}")
    if plan["warnings"]:
        lines.append("")
        lines += [f"⚠ {w}" for w in plan["warnings"]]
    if plan["error"]:
        lines.append(f"\n✗ {plan['error']}")
    return "\n".join(lines)


def _sheet_choice(path: str, section: str) -> dict:
    """{sheet key: sheet} for a DT ("DT_CONFIG") or Weekly ("WEEKLY_CONFIG", key 'sheet_name') file."""
    sheets = excel_file(path).sheet_names
    keys = ["sheet_name"] if section == "WEEKLY_CONFIG" else list(config.DT_CONFIG["sheets"])
    return {k: match_sheet(sheets, section, k)[0] for k in keys}


def _kmz_output_name(src_kmz: str) -> str:
    """'<original> - EDITED.kmz' - also when the source is already last year's EDITED copy (no double suffix)."""
    stem = os.path.splitext(os.path.basename(src_kmz))[0]
    stem = re.sub(r"[\s_\-]*edited\s*$", "", stem, flags=re.IGNORECASE).rstrip()
    return stem + config.GOOGLE_EARTH.get("kmz_edited_suffix", " - EDITED") + ".kmz"


def generate_year(job: str, year: dict, kpi_src, final_src, kmz_src, word_path: str,
                  parent_root=None, progress=None, deliveries=None, template=None) -> dict:
    """
    Makes one report year into 'Edited - السنة X': KPI report (from kpi_src + this year's Weekly/DT data),
    final report (from final_src), and - if kmz_src - the .txt + EDITED .kmz with this year's drive test.
    Every report goes through the year check. Returns {idx, kpi, final, kmz, txt, png, problems, notes, warnings}.
    """
    idx = year["idx"]
    say = progress or (lambda text: None)
    ordinal = config.PREVIOUS_REPORT["ordinals"][idx]
    res = {"idx": idx, "kpi": None, "final": None, "kmz": None, "txt": None, "png": None,
           "problems": [], "notes": [], "warnings": [], "period_warnings": [], "delivery": None}
    year_dir = output_dir(job, create=True, ordinal_idx=idx)
    name, why = (template, "chosen") if template else pick_template(kpi_src, year["dt"])
    set_template(name)
    word_path = template_file_for(word_path, name)
    res["notes"].append(f"Report type {name} ({why}) - template {os.path.basename(word_path)}")
    dt_sheets = _sheet_choice(year["dt"], "DT_CONFIG")

    if kpi_src:
        say(f"السنة {ordinal}: charts + Drive Test metrics...")
        out, note = next_report_path(kpi_src, target_idx=idx)
        if note:
            res["notes"].append(f"KPI report: {note}")
        wk_sheet = _sheet_choice(year["weekly"], "WEEKLY_CONFIG")["sheet_name"]
        image_map = generate_weekly_charts(year["weekly"], wk_sheet, res["warnings"], parent_root=parent_root)
        text_map = extract_dt_metrics(year["dt"], dt_sheets, res["warnings"], parent_root=parent_root)
        say(f"السنة {ordinal}: KPI report...")
        filled = fill_template(word_path, text_map, image_map)
        merge_into_previous_report(kpi_src, out, filled, res["warnings"], target_idx=idx)
        res["kpi"], problems, notes = secure_report_folder(out)
        res["problems"] += problems
        res["notes"] += notes
    if final_src:
        say(f"السنة {ordinal}: final report (نهائي)...")
        out, note = next_report_path(final_src, target_idx=idx)
        if note:
            res["notes"].append(f"Final report: {note}")
        fr = generate_final_report(final_src, out, target_idx=idx, delivery=(deliveries or {}).get(idx),
                                   dt_path=year.get("dt"))
        res["delivery"] = fr["delivery"]
        if fr.get("golive"):
            res["notes"].append(f"Final report: {describe_golive(fr['golive'])}")
        res["notes"] += [f"Final report: {n}" for n in fr["dt_notes"] + [f"Drive test sentence: {c}" for c in fr["dt_changes"]]]
        res["warnings"] += [f"Final report: {w}" for w in fr["warnings"]]
        res["final"], problems, notes = secure_report_folder(out)
        res["problems"] += problems
        res["notes"] += notes
        res["period_warnings"] = check_period_vs_weekly(res["final"], year.get("wk_start"), year.get("wk_end"))
    for label, path in (("KPI report", res["kpi"]), ("Final report", res["final"])):
        if path and not res["problems"] and os.path.normcase(os.path.dirname(path)) != os.path.normcase(year_dir):
            res["problems"].append(f"{label} was saved in '{os.path.basename(os.path.dirname(path))}' "
                                   f"instead of '{os.path.basename(year_dir)}'")

    if kmz_src and not res["problems"]:
        say(f"السنة {ordinal}: Google Earth .txt + .kmz...")
        points = extract_2g_points(year["dt"], dt_sheets["rx_2g"], res["warnings"], parent_root=parent_root)
        cal_year, _ = detect_drive_test_year(points)
        txt_name = txt_export_name(job_base_name(job), cal_year, idx)
        res["txt"] = os.path.join(year_dir, txt_name)
        points.to_csv(res["txt"], sep="\t", index=False, encoding="utf-8")
        out_kmz = os.path.join(year_dir, _kmz_output_name(kmz_src))
        threshold = config.DT_CONFIG["thresholds"]["rx_min_dbm"]
        google_earth.build_edited_kmz(kmz_src, points_to_records(points), threshold, out_kmz, txt_name)
        res["kmz"] = out_kmz
        res["png"] = os.path.join(year_dir, f"{job_base_name(job)}.png")
    return res


def year_folders(job_folder: str) -> list:
    """[(ordinal_idx, path)] of the 'Edited - السنة X' folders of a job, oldest year first."""
    out = []
    for d in output_dirs(job_folder):
        hit = find_ordinal(os.path.basename(d))
        if hit:
            out.append((hit[1], d))
    return sorted(out)


def zip_year_folder(job_folder: str, idx: int, files: list, dest_dir: str) -> str:
    """Zips one year's deliverables into '<job folder> - السنة X.zip' in dest_dir. Returns the zip path."""
    import zipfile
    name = f"{strip_ordinal_phrase(os.path.basename(job_folder))} - السنة {config.PREVIOUS_REPORT['ordinals'][idx]}.zip"
    path = os.path.join(dest_dir, name)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for f in files:
            z.write(f, os.path.basename(f))
    return path


# ==========================================
# 4. DESKTOP GUI APPLICATION
# ==========================================
class CustomMapWindow:
    """
    Step 4 'Custom Map': any KMZ (optional) + any Drive Test sheet 'Time, Date, Latitude, Longitude, <metric>'
    -> a new .kmz with the points, optionally colored by value ranges you set, opened in Google Earth Pro.
    """
    FONT = ("Segoe UI", 9)

    def __init__(self, parent, excel_path: str = "", kmz_path: str = ""):
        self.parent = parent
        self.win = tk.Toplevel(parent)
        self.win.title("Custom Google Earth Map")
        self.win.geometry(f"880x{min(940, self.win.winfo_screenheight() - 90)}")
        self.win.minsize(760, 600)
        self.win.transient(parent)
        self.df, self.records, self.dropped = None, [], 0
        self.rows = []
        self.out_edited = self.name_edited = False
        self.last_out = self.last_xlsx = None
        self.shapes, self.inside = [], None
        self.split_var, self.hide_out_var = tk.BooleanVar(value=False), tk.BooleanVar(value=False)
        self.xlsx_var, self.area_var = tk.BooleanVar(value=True), tk.StringVar()

        self.kmz_var, self.excel_var, self.sheet_var = tk.StringVar(value=kmz_path), tk.StringVar(), tk.StringVar()
        self.col_vars = {k: tk.StringVar() for k, _ in POINT_FIELDS}
        self.color_var, self.legend_var = tk.BooleanVar(value=True), tk.BooleanVar(value=True)
        self.txt_var, self.hide_var = tk.BooleanVar(value=True), tk.BooleanVar(value=True)
        self.name_var, self.out_var, self.preset_var = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self._build()
        self._load_shapes()
        if excel_path and os.path.isfile(excel_path):
            self._load_excel(excel_path)

    # ---------- layout ----------
    def _combo(self, parent, var, width, values=(), state="readonly"):
        cb = ttk.Combobox(parent, textvariable=var, values=list(values), width=width, state=state, font=self.FONT)
        cb.bind("<MouseWheel>", lambda e: "break")  # the wheel must not change the choice by accident
        return cb

    def _build(self):
        f = self.FONT
        # Buttons + status stay at the bottom; the sections scroll when the screen is short
        self.status = tk.Label(self.win, text="", font=f, justify="left", anchor="w", wraplength=820)
        self.status.pack(side="bottom", fill="x", padx=12, pady=(2, 8))
        btns = tk.Frame(self.win)
        btns.pack(side="bottom", fill="x", padx=10, pady=(4, 2))
        canvas = tk.Canvas(self.win, highlightthickness=0)
        bar = ttk.Scrollbar(self.win, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        canvas.pack(side="top", fill="both", expand=True)
        w = tk.Frame(canvas)
        body_id = canvas.create_window((0, 0), window=w, anchor="nw")
        w.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(body_id, width=e.width))

        def wheel(e):
            if canvas.bbox("all") and canvas.bbox("all")[3] > canvas.winfo_height():
                canvas.yview_scroll(-1 if e.delta > 0 else 1, "units")
        self.win.bind("<MouseWheel>", wheel)

        files = tk.LabelFrame(w, text="1. Files", font=("Segoe UI", 10, "bold"), padx=8, pady=4)
        files.pack(fill="x", padx=10, pady=(8, 4))
        tk.Label(files, text="KMZ (optional):", font=f).grid(row=0, column=0, sticky="w")
        kmz_e = tk.Entry(files, textvariable=self.kmz_var, width=78, font=f)
        kmz_e.grid(row=0, column=1, padx=4, pady=2)
        kmz_e.bind("<FocusOut>", lambda e: self._kmz_changed())
        kmz_e.bind("<Return>", lambda e: self._kmz_changed())
        tk.Button(files, text="Browse...", command=self._browse_kmz).grid(row=0, column=2)
        tk.Button(files, text="✕", command=lambda: (self.kmz_var.set(""), self._kmz_changed())).grid(row=0, column=3, padx=(2, 0))
        tk.Label(files, text="Empty = a new KMZ with only the points", fg="#777777", font=("Segoe UI", 8)).grid(
            row=1, column=1, sticky="w", padx=4)
        tk.Label(files, text="Drive Test Excel:", font=f).grid(row=2, column=0, sticky="w")
        tk.Entry(files, textvariable=self.excel_var, width=78, font=f, state="readonly").grid(row=2, column=1, padx=4, pady=2)
        tk.Button(files, text="Browse...", command=self._browse_excel).grid(row=2, column=2)
        tk.Label(files, text="Sheet:", font=f).grid(row=3, column=0, sticky="w")
        self.sheet_cb = self._combo(files, self.sheet_var, 40)
        self.sheet_cb.grid(row=3, column=1, sticky="w", padx=4, pady=2)
        self.sheet_cb.bind("<<ComboboxSelected>>", lambda e: self._load_sheet())

        cols = tk.LabelFrame(w, text="2. Columns (the sheet's order: Time, Date, Latitude, Longitude, metric)",
                             font=("Segoe UI", 10, "bold"), padx=8, pady=4)
        cols.pack(fill="x", padx=10, pady=4)
        self.col_cbs = {}
        for i, (key, label) in enumerate(POINT_FIELDS):
            tk.Label(cols, text=label, font=("Segoe UI", 9, "bold" if key == "metric" else "normal")).grid(
                row=0, column=i, sticky="w", padx=4)
            cb = self._combo(cols, self.col_vars[key], 34 if key == "metric" else 14)
            cb.grid(row=1, column=i, sticky="w", padx=4)
            cb.bind("<<ComboboxSelected>>", lambda e, k=key: self._columns_changed(k))
            self.col_cbs[key] = cb
        self.info_lbl = tk.Label(cols, text="Select a Drive Test Excel file.", fg="#555555", font=f, justify="left")
        self.info_lbl.grid(row=2, column=0, columnspan=5, sticky="w", padx=4, pady=(4, 0))

        colors = tk.LabelFrame(w, text="3. Colors", font=("Segoe UI", 10, "bold"), padx=8, pady=4)
        colors.pack(fill="x", padx=10, pady=4)
        tk.Checkbutton(colors, text="Color the points by value", variable=self.color_var, font=f,
                       command=self._toggle_colors).pack(anchor="w")
        self.ranges_box = tk.Frame(colors)
        self.ranges_box.pack(fill="x")
        top = tk.Frame(self.ranges_box)
        top.pack(fill="x", pady=(2, 4))
        tk.Label(top, text="Preset:", font=f).pack(side="left")
        names = [p["name"] for p in config.GOOGLE_EARTH.get("custom_map_presets", [])] + ["Quartiles of the data"]
        self.preset_cb = self._combo(top, self.preset_var, 26, names)
        self.preset_cb.pack(side="left", padx=4)
        self.preset_cb.bind("<<ComboboxSelected>>", lambda e: self._load_preset())
        tk.Checkbutton(top, text="Show a legend on the map", variable=self.legend_var, font=f).pack(side="left", padx=(16, 0))

        head = tk.Frame(self.ranges_box)
        head.pack(fill="x")
        for text, width in (("From (≥)", 12), ("To (<)", 12), ("Color", 9), ("Points", 10), ("", 4)):
            tk.Label(head, text=text, width=width, anchor="w", font=("Segoe UI", 9, "bold")).pack(side="left", padx=2)
        self.rows_frame = tk.Frame(self.ranges_box)
        self.rows_frame.pack(fill="x")
        bottom = tk.Frame(self.ranges_box)
        bottom.pack(fill="x", pady=(4, 0))
        self.add_btn = tk.Button(bottom, text="+ Add range", command=lambda: self._add_row(None, None, "#00B0F0"))
        self.add_btn.pack(side="left")
        self.counts_lbl = tk.Label(bottom, text="", font=f, fg="#555555", justify="left")
        self.counts_lbl.pack(side="left", padx=10)
        tk.Label(self.ranges_box, text="Empty box = no limit. A value goes to the FIRST range it fits (top to bottom). "
                                       "Points outside every range / without a value keep the plain icon.",
                 fg="#777777", font=("Segoe UI", 8), wraplength=780, justify="left").pack(anchor="w", pady=(4, 0))

        area = tk.LabelFrame(w, text="4. Area - inside / outside", font=("Segoe UI", 10, "bold"), padx=8, pady=4)
        area.pack(fill="x", padx=10, pady=4)
        tk.Checkbutton(area, text="Split the points by a shape in the KMZ (circle / polygon):", variable=self.split_var,
                       font=f, command=self._update_area).grid(row=0, column=0, columnspan=2, sticky="w")
        self.area_cb = self._combo(area, self.area_var, 92)
        self.area_cb.grid(row=1, column=0, columnspan=2, sticky="w", padx=(22, 0), pady=2)
        self.area_cb.bind("<<ComboboxSelected>>", lambda e: (self.split_var.set(True), self._update_area()))
        area_opts = tk.Frame(area)
        area_opts.grid(row=2, column=0, columnspan=2, sticky="w", padx=(22, 0))
        tk.Checkbutton(area_opts, text="Hide the outside points on the map", variable=self.hide_out_var,
                       font=f).pack(side="left")
        tk.Checkbutton(area_opts, text="Save an Excel file: Summary + Inside / Outside sheets", variable=self.xlsx_var,
                       font=f).pack(side="left", padx=12)
        self.area_lbl = tk.Label(area, text="", font=f, fg="#555555", justify="left")
        self.area_lbl.grid(row=3, column=0, columnspan=2, sticky="w", padx=(22, 0), pady=(2, 0))

        out = tk.LabelFrame(w, text="5. Output", font=("Segoe UI", 10, "bold"), padx=8, pady=4)
        out.pack(fill="x", padx=10, pady=4)
        tk.Label(out, text="Point set name:", font=f).grid(row=0, column=0, sticky="w")
        name_e = tk.Entry(out, textvariable=self.name_var, width=60, font=f)
        name_e.grid(row=0, column=1, sticky="w", padx=4, pady=2)
        name_e.bind("<Key>", lambda e: setattr(self, "name_edited", True))
        tk.Label(out, text="Save as:", font=f).grid(row=1, column=0, sticky="w")
        out_e = tk.Entry(out, textvariable=self.out_var, width=78, font=f)
        out_e.grid(row=1, column=1, padx=4, pady=2)
        out_e.bind("<Key>", lambda e: setattr(self, "out_edited", True))
        tk.Button(out, text="Browse...", command=self._browse_out).grid(row=1, column=2)
        opts = tk.Frame(out)
        opts.grid(row=2, column=1, sticky="w")
        tk.Checkbutton(opts, text="Also save the points as .txt", variable=self.txt_var, font=f).pack(side="left")
        tk.Checkbutton(opts, text="Hide the KMZ's other point sets", variable=self.hide_var, font=f).pack(side="left", padx=12)

        tk.Button(btns, text="🗺 Build KMZ & Open Google Earth", command=self.build, bg="#0F5C7E", fg="white",
                  font=("Segoe UI", 10, "bold"), padx=10, pady=3).pack(side="left")
        self.shot_btn = tk.Button(btns, text="📷 Capture Screenshot", command=self.capture, padx=8, pady=3, state="disabled")
        self.shot_btn.pack(side="left", padx=8)
        self.xlsx_btn = tk.Button(btns, text="📊 Open Excel", command=lambda: os.startfile(self.last_xlsx),
                                  padx=8, pady=3, state="disabled")
        self.xlsx_btn.pack(side="left")
        tk.Button(btns, text="Close", command=self.win.destroy, padx=12, pady=3).pack(side="right")

    # ---------- files / sheet / columns ----------
    def _browse_kmz(self):
        start = os.path.dirname(self.kmz_var.get() or self.excel_var.get()) or None
        path = filedialog.askopenfilename(parent=self.win, title="Select the KMZ", initialdir=start,
                                          filetypes=[("Google Earth KMZ", "*.kmz")])
        if path:
            self.kmz_var.set(os.path.normpath(path))
            self._kmz_changed()

    def _kmz_changed(self):
        self._update_defaults()
        self._load_shapes()

    def _load_shapes(self):
        """Fills the area list from the KMZ's polygons / circles (circles and yellow shapes first)."""
        kmz = self.kmz_var.get().strip()
        if getattr(self, "_shapes_of", None) == kmz:
            return
        self._shapes_of, self.shapes = kmz, []
        error = ""
        if kmz and os.path.isfile(kmz):
            try:
                self.shapes = google_earth.list_area_shapes(kmz)
            except Exception as e:
                error = f"Could not read the shapes in the KMZ: {e}"
        self.area_cb.config(values=[s["label"] for s in self.shapes])
        self.area_var.set(self.shapes[0]["label"] if self.shapes else "")
        self._no_shape_msg = error or ("No polygon or circle found in this KMZ." if kmz else
                                       "Select a KMZ (section 1) that has the area drawn on it.")
        self._update_area()

    def _shape(self):
        return next((s for s in self.shapes if s["label"] == self.area_var.get()), None)

    def _update_area(self):
        """Marks each point inside / outside the chosen shape and shows the counts and averages."""
        self.inside = None
        shape = self._shape()
        if not shape:
            self.area_lbl.config(text=self._no_shape_msg, fg="#B25900" if self.split_var.get() else "#777777")
            return
        if not self.split_var.get():
            self.area_lbl.config(text="Tick the box to split the points into inside / outside this shape.",
                                 fg="#777777")
            return
        if not self.records:
            self.area_lbl.config(text="Select the Drive Test sheet first.", fg="#777777")
            return
        self.inside = google_earth.points_inside(self.records, shape)
        unit = self._unit()
        ins = [p for p, i in zip(self.records, self.inside) if i]
        outs = [p for p, i in zip(self.records, self.inside) if not i]
        text = (f"{describe_stats('Inside', value_stats(ins, unit), unit)}\n"
                f"{describe_stats('Outside', value_stats(outs, unit), unit)}")
        self.area_lbl.config(text=text, fg="#1B7F3B" if ins else "#B25900")

    def _browse_excel(self):
        start = os.path.dirname(self.excel_var.get() or self.kmz_var.get()) or None
        path = filedialog.askopenfilename(parent=self.win, title="Select the Drive Test Excel file", initialdir=start,
                                          filetypes=[("Excel files", "*.xlsx *.xls *.xlsm")])
        if path:
            self._load_excel(os.path.normpath(path))

    def _browse_out(self):
        cur = self.out_var.get()
        path = filedialog.asksaveasfilename(parent=self.win, title="Save the new KMZ as", defaultextension=".kmz",
                                            initialdir=os.path.dirname(cur) or None,
                                            initialfile=os.path.basename(cur), filetypes=[("Google Earth KMZ", "*.kmz")])
        if path:
            self.out_var.set(os.path.normpath(path))
            self.out_edited = True

    def _load_excel(self, path: str):
        try:
            self.xls = excel_file(path)
            sheets = self.xls.sheet_names
        except Exception as e:
            messagebox.showerror("Excel Error", f"Could not open the file:\n{e}", parent=self.win)
            return
        self.excel_var.set(path)
        self.sheet_cb.config(values=sheets)
        # First sheet that looks like 'Time, Date, Latitude, Longitude, <metric>'
        pick = sheets[0]
        for s in sheets:
            try:
                g = guess_point_columns(read_point_sheet(self.xls, s).head(200))
            except Exception:
                continue
            if all(k in g for k in ("lat", "lon", "metric")):
                pick = s
                break
        self.sheet_var.set(pick)
        self._load_sheet()

    def _load_sheet(self):
        try:
            self.df = read_point_sheet(self.xls, self.sheet_var.get())
        except Exception as e:
            self.df = None
            messagebox.showerror("Sheet Error", f"Could not read the sheet:\n{e}", parent=self.win)
            return
        names = [c for c in self.df.columns if not c.startswith("Unnamed")]
        guess = guess_point_columns(self.df)
        self.event_cols = guess.get("events", [])
        for key, _ in POINT_FIELDS:
            extra = [EVENTS_METRIC] if key == "metric" and self.event_cols else []
            self.col_cbs[key].config(values=([""] if key in ("time", "date") else []) + names + extra)
            self.col_vars[key].set(guess.get(key, ""))
        self._columns_changed("metric")

    def _columns_changed(self, key):
        self._read_records()
        if key == "metric":
            preset, ranges = default_ranges(self.col_vars["metric"].get(), [p["value"] for p in by_event_order(self.records)])
            self.preset_var.set(preset)
            self._set_rows(ranges)
            events = preset == "Events"  # one row per event: no presets / extra ranges
            self.preset_cb.config(state="disabled" if events else "readonly")
            self.add_btn.config(state="disabled" if events else "normal")
        self._update_defaults()
        self._update_counts()
        self._update_area()

    def _read_records(self):
        self.records, self.dropped = [], 0
        cols = {k: v.get() for k, v in self.col_vars.items()}
        cols["events"] = getattr(self, "event_cols", [])
        if self.df is None or not all(cols[k] for k in ("lat", "lon", "metric")):
            self.info_lbl.config(text="Choose the Latitude, Longitude and Metric columns.", fg="#B25900")
            return
        try:
            self.records, self.dropped = custom_point_records(self.df, cols)
        except Exception as e:
            self.info_lbl.config(text=f"Could not read the columns: {e}", fg="red")
            return
        vals = [p["value"] for p in self.records if p["value"] is not None]
        unit = self._unit()
        text = f"{len(self.records)} points with coordinates"
        if self.dropped:
            text += f" ({self.dropped} rows without valid coordinates skipped)"
        if cols["metric"] == EVENTS_METRIC:
            text += "   ·   " + describe_stats("Events", value_stats(self.records)).split(" events ", 1)[1]
            text += f"\n   from the columns: {', '.join(cols['events'])}"
        elif vals:
            text += (f"   ·   {cols['metric']}: min {min(vals):g}, average {sum(vals) / len(vals):.2f}, "
                     f"max {max(vals):g} {unit}".rstrip())
            if unit == "dBm" and "dbm" not in cols["metric"].lower():
                text += "  (dBm: every value is between -140 and -10)"
        missing = len(self.records) - len(vals)
        if missing:
            text += f"   ·   {missing} without a value"
        self.info_lbl.config(text=text, fg="#B25900" if not self.records or not vals else "#1B7F3B")

    def _unit(self) -> str:
        """The metric's unit from its name, or 'dBm' when every value looks like a signal level."""
        return metric_unit(self.col_vars["metric"].get(), [p["value"] for p in self.records])

    def _update_defaults(self):
        metric = self.col_vars["metric"].get()
        short = "Events" if metric == EVENTS_METRIC else re.sub(r"[\\/:*?\"<>|]+", "", metric).strip(" .-") or "points"
        if not self.name_edited:
            self.name_var.set(f"{self.sheet_var.get()} - {short}" if self.sheet_var.get() else short)
        if not self.out_edited:
            src = self.kmz_var.get().strip() or self.excel_var.get().strip()
            if src:
                stem = re.sub(r"[\s_\-]*edited\s*$", "", os.path.splitext(os.path.basename(src))[0], flags=re.I)
                self.out_var.set(os.path.join(os.path.dirname(src), f"{stem} - {short[:40]}.kmz"))

    # ---------- color ranges ----------
    def _toggle_colors(self):
        if self.color_var.get():
            self.ranges_box.pack(fill="x")
        else:
            self.ranges_box.pack_forget()

    def _load_preset(self):
        name = self.preset_var.get()
        if name == "Quartiles of the data":
            _, ranges = default_ranges("", [p["value"] for p in self.records], quartiles=True)
        else:
            preset = next((p for p in config.GOOGLE_EARTH.get("custom_map_presets", []) if p["name"] == name), None)
            if not preset:
                return
            ranges = [list(r) for r in preset["ranges"]]
        self._set_rows(ranges)
        self._update_counts()

    def _set_rows(self, ranges):
        for r in self.rows:
            r["frame"].destroy()
        self.rows = []
        for lo, hi, color in ranges:
            self._add_row(lo, hi, color, update=False)

    def _add_row(self, lo, hi, color, update=True):
        fr = tk.Frame(self.rows_frame)
        fr.pack(fill="x", pady=1)
        if isinstance(lo, str):  # an event: its name instead of From / To
            row = {"frame": fr, "event": lo, "color": color}
            tk.Label(fr, text=lo, width=27, anchor="w", font=("Segoe UI", 9, "bold")).pack(side="left", padx=2)
        else:
            row = {"frame": fr, "lo": tk.StringVar(value="" if lo is None else f"{lo:g}"),
                   "hi": tk.StringVar(value="" if hi is None else f"{hi:g}"), "color": color}
        for key in (() if "event" in row else ("lo", "hi")):
            e = tk.Entry(fr, textvariable=row[key], width=13, font=self.FONT)
            e.pack(side="left", padx=2)
            row[f"{key}_entry"] = e
            row[key].trace_add("write", lambda *a: self._update_counts())
        row["btn"] = tk.Button(fr, width=8, bg=color, activebackground=color, relief="raised",
                               command=lambda r=row: self._pick_color(r))
        row["btn"].pack(side="left", padx=4)
        row["count"] = tk.Label(fr, width=10, anchor="w", font=self.FONT)
        row["count"].pack(side="left", padx=2)
        tk.Button(fr, text="✕", fg="#C62828", command=lambda r=row: self._remove_row(r)).pack(side="left", padx=2)
        for text, d in (("▲", -1), ("▼", 1)):
            tk.Button(fr, text=text, command=lambda r=row, d=d: self._move_row(r, d)).pack(side="left")
        self.rows.append(row)
        if update:
            self._update_counts()

    def _pick_color(self, row):
        _, hex_color = colorchooser.askcolor(color=row["color"], parent=self.win, title="Point color")
        if hex_color:
            row["color"] = hex_color.upper()
            row["btn"].config(bg=hex_color, activebackground=hex_color)

    def _remove_row(self, row):
        row["frame"].destroy()
        self.rows.remove(row)
        self._update_counts()

    def _move_row(self, row, d):
        i = self.rows.index(row)
        j = i + d
        if 0 <= j < len(self.rows):
            self.rows[i], self.rows[j] = self.rows[j], self.rows[i]
            for r in self.rows:
                r["frame"].pack_forget()
            for r in self.rows:
                r["frame"].pack(fill="x", pady=1)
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
                lo, hi = self._num(r["lo"].get()), self._num(r["hi"].get())
                if lo is not None and hi is not None and lo >= hi:
                    raise ValueError(f"Range {i}: 'From' ({lo:g}) must be smaller than 'To' ({hi:g})")
                ranges.append((lo, hi, r["color"]))
            except ValueError as e:
                ok = False
                bad = bad or (str(e) if "Range" in str(e) else f"Range {i}: not a number")
            if mark:
                for key in ("lo_entry", "hi_entry"):
                    r[key].config(bg="white" if ok else "#FFD7D7")
        if bad:
            raise ValueError(bad)
        return ranges

    def _update_counts(self):
        try:
            ranges = self._parse_ranges()
        except ValueError as e:
            self.counts_lbl.config(text=f"⚠ {e}", fg="red")
            return
        groups, outside, no_value = classify_points(self.records, ranges)
        for r, g in zip(self.rows, groups):
            r["count"].config(text=str(len(g)), fg="#555555" if g else "#B25900")
        parts = [f"Outside every range: {len(outside)}", f"No value: {len(no_value)}"]
        self.counts_lbl.config(text="   ·   ".join(parts), fg="#B25900" if outside else "#555555")

    # ---------- build / screenshot ----------
    def build(self):
        kmz, excel, out = self.kmz_var.get().strip(), self.excel_var.get().strip(), self.out_var.get().strip()
        metric = self.col_vars["metric"].get()
        if not excel or self.df is None:
            messagebox.showwarning("No Excel", "Select the Drive Test Excel file and a sheet first.", parent=self.win)
            return
        if not self.records:
            messagebox.showwarning("No Points", "No points with valid coordinates - check the chosen columns.",
                                   parent=self.win)
            return
        if kmz and not os.path.isfile(kmz):
            messagebox.showwarning("KMZ Not Found", f"This KMZ does not exist:\n{kmz}", parent=self.win)
            return
        if not out:
            messagebox.showwarning("No Output", "Choose where to save the new KMZ.", parent=self.win)
            return
        if not out.lower().endswith(".kmz"):
            out += ".kmz"
        if kmz and os.path.normcase(os.path.abspath(out)) == os.path.normcase(os.path.abspath(kmz)):
            messagebox.showwarning("Same File", "The output must not replace the original KMZ - choose another name.",
                                   parent=self.win)
            return
        if os.path.exists(out) and not messagebox.askyesno("File Exists", f"Replace the existing file?\n\n{out}",
                                                           parent=self.win):
            return

        shape = None
        if self.split_var.get():
            shape = self._shape()
            if not shape:
                messagebox.showwarning("No Area", f"{self._no_shape_msg}\n\nOr untick 'Split the points'.",
                                       parent=self.win)
                return
            self._update_area()

        unit = self._unit()
        fmt_v = lambda v: "n/a" if v is None else v if isinstance(v, str) else f"{v:g} {unit}".rstrip()
        what = "Event" if metric == EVENTS_METRIC else metric
        where = {}
        if shape:
            where = {id(p): " | Inside" if i else " | Outside" for p, i in zip(self.records, self.inside)}
        with_desc = lambda ps: [dict(p, desc=f"{p['date']} {p['time']} | {what}: {fmt_v(p['value'])}".strip()
                                     + where.get(id(p), "")) for p in ps]
        ranges, rows = None, []
        if self.color_var.get():
            try:
                ranges = self._parse_ranges()
            except ValueError as e:
                messagebox.showerror("Color Ranges", str(e), parent=self.win)
                return
            if not ranges:
                messagebox.showwarning("Color Ranges", "Add at least one range, or untick 'Color the points'.",
                                       parent=self.win)
                return
            rows = [(color, range_label(lo, hi, unit)) for lo, hi, color in ranges]
            _, outside, no_value = classify_points(self.records, ranges)
            for label, ps in (("Outside the ranges", outside), ("No value", no_value)):
                if ps:
                    rows.append((None, label))
            saved = load_user_settings().get("custom_map_ranges", {})
            keep = []
            if metric == EVENTS_METRIC:  # keep the colors of other sheets' events (Call Setup / HTTP End...)
                names = {r[0] for r in ranges}
                keep = [r for r in saved.get(metric, []) if isinstance(r[0], str) and r[0] not in names]
            saved[metric] = keep + [list(r) for r in ranges]
            save_user_setting("custom_map_ranges", saved)

        def make_groups(points):
            """One sub-folder per color range (+ outside the ranges / no value), or one plain folder."""
            if not ranges:
                return [{"label": f"{metric} ({len(points)})", "color": None, "points": with_desc(points)}]
            in_ranges, outside, no_value = classify_points(points, ranges)
            out = [{"label": f"{range_label(lo, hi, unit)} ({len(ps)})", "color": color, "points": with_desc(ps)}
                   for (lo, hi, color), ps in zip(ranges, in_ranges)]
            for label, ps in (("Outside the ranges", outside), ("No value", no_value)):
                if ps:
                    out.append({"label": f"{label} ({len(ps)})", "color": None, "points": with_desc(ps)})
            return out

        notes, stat_lines = [], []
        if shape:
            ins = [p for p, i in zip(self.records, self.inside) if i]
            outs = [p for p, i in zip(self.records, self.inside) if not i]
            groups = []
            for label, ps, visible in ((f"Inside {shape['name']}", ins, True),
                                       ("Outside", outs, not self.hide_out_var.get())):
                sub = make_groups(ps)
                g = ({"label": f"{label} ({len(ps)})", "color": None, "points": sub[0]["points"]} if not ranges
                     else {"label": f"{label} ({len(ps)})", "groups": sub})
                if not visible:
                    g["visible"] = False
                groups.append(g)
            stat_lines = [describe_stats(lbl, value_stats(ps, unit), unit) for lbl, ps in
                          (("Inside", ins), ("Outside", outs), ("All", self.records))]
            notes = [describe_stats(lbl, value_stats(ps, unit), unit, power=False)  # legend: plain average only
                     for lbl, ps in (("Inside", ins), ("Outside", outs))]
        else:
            groups = make_groups(self.records)
        legend = None
        if ranges and self.legend_var.get():
            legend = google_earth.make_legend_png(metric, rows, notes)

        data_name = self.name_var.get().strip() or metric
        try:
            os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
            res = google_earth.build_points_kmz(kmz or None, groups, out, data_name, legend_png=legend,
                                                hide_others=self.hide_var.get(), strict=False)
        except PermissionError:
            messagebox.showerror("Could Not Save", f"Could not write:\n{out}\n\nIs it open in Google Earth? "
                                                   "Close it and try again.", parent=self.win)
            return
        except Exception as e:
            messagebox.showerror("KMZ Error", f"{e}\n\nDetails:\n{traceback.format_exc()}", parent=self.win)
            return

        lines = [f"✓ {os.path.basename(out)}: {len(self.records)} points in '{data_name}'"]
        if ranges:
            lines.append("   " + "  ·  ".join(g["label"] for g in make_groups(self.records)))
        if shape:
            lines.append(f"✓ Area '{shape['name']}': " + "  ·  ".join(stat_lines[:2])
                         + ("  (outside points hidden on the map)" if self.hide_out_var.get() else ""))
        if not kmz:
            lines.append("✓ New KMZ (no original KMZ was selected)")
        elif res["top_level"]:
            lines.append("⚠ The KMZ has no single main folder - the points were added at its top level")
        else:
            lines.append(f"✓ Added inside the KMZ folder '{res['main_folder']}'")
        if res["hidden"]:
            lines.append(f"✓ Other point sets hidden: {', '.join(res['hidden'])}")
        if self.txt_var.get():
            txt = os.path.splitext(out)[0] + ".txt"
            keys = [(k, self.col_vars[k].get()) for k, _ in POINT_FIELDS if self.col_vars[k].get()]
            field = {"time": "time", "date": "date", "lat": "lat", "lon": "lon", "metric": "value"}
            table = pd.DataFrame([{name: p[field[k]] for k, name in keys} for p in self.records])
            if shape:
                table["Area"] = ["Inside" if i else "Outside" for i in self.inside]
            table.to_csv(txt, sep="\t", index=False, encoding="utf-8")
            lines.append(f"✓ Points also saved as {os.path.basename(txt)}")
        self.last_xlsx = None
        if shape and self.xlsx_var.get():
            xlsx = os.path.splitext(out)[0] + " - inside-outside.xlsx"
            try:
                write_area_excel(xlsx, self.df, self.records, self.inside,
                                 {"area": f"{shape['name']} ({shape['desc']})", "excel": excel,
                                  "sheet": self.sheet_var.get(), "metric": metric, "unit": unit, "events": self.event_cols}, ranges)
                self.last_xlsx = xlsx
                lines.append(f"✓ Excel saved → {xlsx}")
            except PermissionError:
                lines.append(f"⚠ Could not save the Excel file (is it open in Excel? close it and build again):\n   {xlsx}")
            except Exception as e:
                lines.append(f"⚠ Could not save the Excel file: {e}")
        self.xlsx_btn.config(state="normal" if self.last_xlsx else "disabled")
        google_earth.open_in_google_earth(out)
        lines.append("→ Opening in Google Earth Pro... press 📷 when the map looks good.")
        self.last_out = out
        self.shot_btn.config(state="normal")
        self.status.config(text="\n".join(lines), fg="#B25900" if any(l.startswith("⚠") for l in lines) else "#1B7F3B")

    def capture(self):
        if not self.last_out:
            return
        hwnd = google_earth.find_google_earth_window()
        if not hwnd:
            messagebox.showwarning("Google Earth Not Found", "Google Earth Pro is not open.", parent=self.win)
            return
        png = os.path.splitext(self.last_out)[0] + ".png"
        if os.path.exists(png) and not messagebox.askyesno("Overwrite?", f"Replace the existing screenshot?\n\n{png}",
                                                           parent=self.win):
            return
        google_earth.bring_to_front(hwnd)

        def grab():
            try:
                w, h = google_earth.capture_google_earth(hwnd, png)
                self.win.lift()
                self.status.config(text=self.status.cget("text") + f"\n✓ Screenshot saved ({w}×{h}) → {png}",
                                   fg="#1B7F3B")
            except Exception as e:
                messagebox.showerror("Screenshot Error", f"{e}\n\nDetails:\n{traceback.format_exc()}", parent=self.win)
        self.win.after(800, grab)


class TelecomReportGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Telecom Performance Report Generator")
        self.root.geometry("870x840")
        self.root.minsize(700, 400)
        self.root.resizable(True, True)

        # Scrollable body: all content lives in `body`; the scrollbar only shows when content is taller than the window
        outer = tk.Frame(self.root)
        outer.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(outer, highlightthickness=0)
        self.vscroll = ttk.Scrollbar(outer, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.vscroll.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        body = tk.Frame(self.canvas)
        self.body = body
        self._body_window = self.canvas.create_window((0, 0), window=body, anchor="nw")
        body.bind("<Configure>", lambda e: self._update_scrollbar())
        self.canvas.bind("<Configure>", self._on_canvas_resize)
        self.root.bind_all("<MouseWheel>", self._on_mousewheel)

        self.weekly_var = tk.StringVar()
        self.dt_var = tk.StringVar()
        self.word_var = tk.StringVar()

        # Restore last-used Word template (only if the file still exists)
        last_template = load_user_settings().get("word_template_path", "")
        if last_template and os.path.isfile(last_template):
            self.word_var.set(last_template)

        self.weekly_sheet_var = tk.StringVar(value=config.WEEKLY_CONFIG["sheet_name"])
        self.dt_sheet_vars, self.dt_combos = {}, {}

        pad = {"padx": 8, "pady": 4}

        # Step 0: download a new job's attachments from Outlook into its own folder
        dl_frame = tk.LabelFrame(body, text="Step 0: Download a New Job from Outlook", font=("Segoe UI", 10, "bold"), padx=10, pady=6)
        dl_frame.pack(fill="x", padx=14, pady=(10, 4))
        dl_btns = tk.Frame(dl_frame)
        dl_btns.pack(anchor="w")
        tk.Button(dl_btns, text="📥 Download Job Attachments from Outlook...", command=self.open_download_dialog,
                  padx=8, pady=3).pack(side="left", padx=(0, 8))
        tk.Button(dl_btns, text="🗓 Check a Job Folder for Years to Generate...", command=self.check_years_dialog,
                  padx=8, pady=3).pack(side="left")
        self.capture_queue = []  # multi-year: [{idx, kmz, png}] screenshots still to take
        self.dl_label = tk.Label(
            dl_frame, text=f"Pick an email from Inbox → {' → '.join(config.OUTLOOK['inbox_subfolder'])}; its attachments "
                           f"are saved to a new folder in {jobs_month_folder()} named after the subject, then loaded below.",
            fg="#555555", font=("Segoe UI", 9), justify="left", anchor="w", wraplength=800
        )
        self.dl_label.pack(anchor="w", pady=(4, 0))

        file_frame = tk.LabelFrame(body, text="Step 1: Select Input & Template Files", font=("Segoe UI", 10, "bold"), padx=10, pady=6)
        file_frame.pack(fill="x", padx=14, pady=(10, 4))

        tk.Label(file_frame, text="Weekly OSS Report (.xlsx):", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", **pad)
        tk.Entry(file_frame, textvariable=self.weekly_var, width=54).grid(row=0, column=1, **pad)
        tk.Button(file_frame, text="Browse...", command=self.browse_weekly).grid(row=0, column=2, **pad)

        tk.Label(file_frame, text="Drive Test Report (.xlsx):", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", **pad)
        tk.Entry(file_frame, textvariable=self.dt_var, width=54).grid(row=1, column=1, **pad)
        tk.Button(file_frame, text="Browse...", command=self.browse_dt).grid(row=1, column=2, **pad)
        self.dt_autofill_label = tk.Label(file_frame, text="", fg="green", font=("Segoe UI", 9, "bold"))
        self.dt_autofill_label.grid(row=1, column=3, sticky="w")

        tk.Label(file_frame, text="Word Template (.docx):", font=("Segoe UI", 9, "bold")).grid(row=2, column=0, sticky="w", **pad)
        tk.Entry(file_frame, textvariable=self.word_var, width=54).grid(row=2, column=1, **pad)
        tk.Button(file_frame, text="Browse...", command=self.browse_word).grid(row=2, column=2, **pad)

        # Previous-year report notice (filled after the Weekly file is selected)
        self.prev_report = None  # dict(path, output_path, note) when last year's report is found
        self.prev_report_label = tk.Label(
            file_frame, text="", font=("Segoe UI", 9, "bold"), justify="left", anchor="w", wraplength=800
        )
        self.prev_report_label.grid(row=3, column=0, columnspan=4, sticky="w", padx=8, pady=(2, 4))

        # Final committee report (تقرير نهائى) notice + generate-only button
        self.final_report = None  # dict(path, output_path, note) when last year's final report is found
        final_row = tk.Frame(file_frame)
        final_row.grid(row=4, column=0, columnspan=4, sticky="w", padx=8, pady=(0, 4))
        self.final_report_label = tk.Label(final_row, text="", font=("Segoe UI", 9, "bold"),
                                           justify="left", anchor="w", wraplength=640)
        self.final_report_label.pack(side="left")
        self.final_only_btn = tk.Button(final_row, text="Generate نهائى only", command=self.generate_final_only,
                                        padx=6, pady=1, state="disabled")
        self.final_only_btn.pack(side="left", padx=(10, 0))

        # Year ordinal: automatic (next year) or chosen manually - used for both reports' names and texts
        self.AUTO_ORDINAL = "Auto (next year)"
        year_row = tk.Frame(file_frame)
        year_row.grid(row=5, column=0, columnspan=4, sticky="w", padx=8, pady=(0, 4))
        tk.Label(year_row, text="Output year (ordinal):", font=("Segoe UI", 9, "bold")).pack(side="left")
        self.ordinal_var = tk.StringVar(value=self.AUTO_ORDINAL)
        ordinal_combo = ttk.Combobox(year_row, textvariable=self.ordinal_var, state="readonly", width=18,
                                     values=[self.AUTO_ORDINAL] + config.PREVIOUS_REPORT["ordinals"])
        ordinal_combo.pack(side="left", padx=8)
        ordinal_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_reports())
        tk.Label(year_row, text="applies to both reports' file names and the year words inside them",
                 fg="#555555", font=("Segoe UI", 8)).pack(side="left")

        # Report type: 2G-3G or 2G-4G (own Weekly / DT settings + Word template) - automatic from the KPI report
        self.AUTO_TEMPLATE = "Auto (from the KPI report)"
        type_row = tk.Frame(file_frame)
        type_row.grid(row=6, column=0, columnspan=4, sticky="w", padx=8, pady=(0, 4))
        tk.Label(type_row, text="Report type (template):", font=("Segoe UI", 9, "bold")).pack(side="left")
        self.template_var = tk.StringVar(value=self.AUTO_TEMPLATE)
        template_combo = ttk.Combobox(type_row, textvariable=self.template_var, state="readonly", width=24,
                                      values=[self.AUTO_TEMPLATE] + list(config.TEMPLATES))
        template_combo.pack(side="left", padx=8)
        template_combo.bind("<<ComboboxSelected>>", lambda e: self.update_template())
        self.template_label = tk.Label(type_row, text=f"{active_template()} (default)", fg="#555555",
                                       font=("Segoe UI", 8), justify="left", anchor="w", wraplength=520)
        self.template_label.pack(side="left")

        # No drive test (security reasons): the report is made from the Weekly data only (…_no_kpi.docx templates)
        no_dt_row = tk.Frame(file_frame)
        no_dt_row.grid(row=7, column=0, columnspan=4, sticky="w", padx=8, pady=(0, 4))
        self.no_dt_var = tk.BooleanVar(value=False)
        tk.Checkbutton(no_dt_row, text="No Drive Test (Weekly data only)", variable=self.no_dt_var,
                       font=("Segoe UI", 9, "bold"), command=self.toggle_no_dt).pack(side="left")
        tk.Label(no_dt_row, text="the drive test was not possible (e.g. security reasons) - uses the …_no_kpi.docx "
                                 "template and leaves out last year's drive test part", fg="#555555",
                 font=("Segoe UI", 8)).pack(side="left", padx=(6, 0))

        sheet_frame = tk.LabelFrame(body, text="Step 2: Target Excel Sheets", font=("Segoe UI", 10, "bold"), padx=10, pady=6)
        sheet_frame.pack(fill="x", padx=14, pady=4)

        self.weekly_chart_label = tk.Label(sheet_frame, text="", font=("Segoe UI", 9, "bold"), fg="#0F5C7E")
        self.weekly_chart_label.grid(row=0, column=0, sticky="w", **pad)
        self.weekly_combo = ttk.Combobox(sheet_frame, textvariable=self.weekly_sheet_var, width=44, state="readonly")
        self.weekly_combo.grid(row=0, column=1, sticky="w", **pad)
        self.sheet_frame = sheet_frame
        self._dt_row_widgets = []
        self._build_dt_rows()

        preview_frame = tk.LabelFrame(body, text="Step 3: Live Extracted Metrics & Column Match Warnings", font=("Segoe UI", 10, "bold"), padx=10, pady=6)
        preview_frame.pack(fill="x", padx=14, pady=4)

        self.preview_text = tk.Text(preview_frame, height=7, width=90, font=("Consolas", 9), bg="#F8F9FA", fg="#333333")
        self.preview_text.pack(fill="x", padx=2, pady=2)
        self.preview_text.insert(tk.END, "Browse a Drive Test report above to live-preview extracted KPI values here...")
        self.preview_text.config(state="disabled")

        # Step 4: Google Earth (2G points -> .txt + EDITED .kmz -> screenshot)
        ge_frame = tk.LabelFrame(body, text="Step 4: Google Earth Map (2G Drive Test points)", font=("Segoe UI", 10, "bold"), padx=10, pady=6)
        ge_frame.pack(fill="x", padx=14, pady=4)
        ge_btns = tk.Frame(ge_frame)
        ge_btns.pack(anchor="w")
        tk.Button(
            ge_btns, text="① Export .txt + Build EDITED .kmz & Open Google Earth",
            command=self.export_google_earth, padx=8, pady=3
        ).pack(side="left", padx=(0, 8))
        tk.Button(
            ge_btns, text="② 📷 Capture Google Earth Screenshot",
            command=self.capture_google_earth, padx=8, pady=3
        ).pack(side="left")
        tk.Button(
            ge_btns, text="🎨 Custom Map...", command=self.open_custom_map, padx=8, pady=3
        ).pack(side="left", padx=(8, 0))
        self.ge_label = tk.Label(
            ge_frame, text="Load a Drive Test file first, then press ①. Check the map in Google Earth, then press ②.",
            fg="#555555", font=("Segoe UI", 9), justify="left", anchor="w", wraplength=800
        )
        self.ge_label.pack(anchor="w", pady=(4, 0))

        # Step 5: Outlook Reply-All with the 4 deliverables (opened for review, never sent automatically)
        mail_frame = tk.LabelFrame(body, text="Step 5: Reply to the Request Email (Outlook)", font=("Segoe UI", 10, "bold"), padx=10, pady=6)
        mail_frame.pack(fill="x", padx=14, pady=4)
        tk.Button(
            mail_frame, text="📧 Find Request Email & Open Reply-All with Attachments",
            command=self.reply_by_email, padx=8, pady=3
        ).pack(anchor="w")
        self.mail_label = tk.Label(
            mail_frame, text=f"Searches Inbox → {' → '.join(config.OUTLOOK['inbox_subfolder'])} for the latest email whose subject "
                             "matches this job folder's name. You review the reply and press Send yourself.",
            fg="#555555", font=("Segoe UI", 9), justify="left", anchor="w", wraplength=800
        )
        self.mail_label.pack(anchor="w", pady=(4, 0))

        self.status_label = tk.Label(body, text="Ready. Select files to begin.", fg="#555555", font=("Segoe UI", 9))
        self.status_label.pack(pady=(4, 2))

        self.run_btn = tk.Button(
            body,
            text="Generate Updated Word Report",
            command=self.run_pipeline,
            bg="#0F5C7E",
            fg="white",
            font=("Segoe UI", 11, "bold"),
            padx=20,
            pady=6
        )
        self.run_btn.pack(pady=(2, 10))

    # ---------- Google Earth ----------
    def open_custom_map(self):
        """Independent of the job: any KMZ + any Drive Test sheet/metric, optionally colored by value ranges."""
        dt = self.dt_var.get().strip()
        kmz = ""
        if dt and os.path.isfile(dt):
            try:
                sources = google_earth.find_source_kmz(os.path.dirname(os.path.abspath(dt)))
                kmz = sources[0] if len(sources) == 1 else ""
            except OSError:
                pass
        CustomMapWindow(self.root, excel_path=dt if dt and os.path.isfile(dt) else "", kmz_path=kmz)

    def export_google_earth(self):
        dt_path = self.dt_var.get().strip()
        if not dt_path or not os.path.isfile(dt_path):
            messagebox.showwarning("No Drive Test File", "Please select (or autofill) the Drive Test Excel file first.")
            return
        folder = os.path.dirname(os.path.abspath(dt_path))
        folder_name = os.path.basename(folder)
        if not self._confirm_names(lambda: match_checks(dt=dt_path, metrics=False,
                                                        dt_sheets={"rx_2g": self.dt_sheet_vars["rx_2g"].get()})):
            return
        sheet = self.dt_sheet_vars["rx_2g"].get()
        warnings_list = []
        try:
            points = extract_2g_points(dt_path, sheet, warnings_list, parent_root=self.root)
            year, year_note = detect_drive_test_year(points)
            out_hit = find_ordinal(os.path.basename(self._job_output_dir(folder)))
            txt_name = txt_export_name(folder_name, year, out_hit[1] if out_hit else None)
            lines = []

            # 1. Find the original .kmz and check it has exactly ONE main folder (stop otherwise)
            sources = google_earth.find_source_kmz(folder)
            if len(sources) != 1:
                reason = "No original .kmz" if not sources else f"{len(sources)} original .kmz files"
                src = filedialog.askopenfilename(
                    title=f"{reason} found - select the ORIGINAL .kmz to use",
                    initialdir=folder, filetypes=[("Google Earth KMZ", "*.kmz")]
                )
                if not src:
                    self.ge_label.config(fg="#B25900", text="⚠ No .kmz selected - operation cancelled.")
                    return
            else:
                src = sources[0]
            try:
                main_folder = google_earth.get_main_folder(src)
            except google_earth.KmzStructureError as e:
                self.ge_label.config(fg="red", text=f"✗ Stopped - nothing was exported.\n{e}")
                messagebox.showerror("KMZ Structure Problem", f"{e}\n\nOperation stopped - nothing was exported.")
                return

            # 2. Tab-delimited .txt named with the drive test year (saved in the 'Edited' sub-folder)
            out_dir = self._job_output_dir(folder, create=True)
            txt_path = os.path.join(out_dir, txt_name)
            points.to_csv(txt_path, sep="\t", index=False, encoding="utf-8")
            lines.append(f"✓ Exported {len(points)} points → {txt_name}")
            if year_note:
                lines.append(f"⚠ {year_note}")

            # 3. EDITED .kmz: points placed inside the main folder (like Google Earth's .txt import)
            out_kmz = os.path.join(out_dir, os.path.basename(google_earth.edited_kmz_path(src)))
            threshold = config.DT_CONFIG["thresholds"]["rx_min_dbm"]
            try:
                counts = google_earth.build_edited_kmz(src, points_to_records(points), threshold, out_kmz, txt_name)
            except PermissionError:
                raise ReportAutomationError(
                    f"Could not write:\n{out_kmz}\n\nIt may be open/locked (e.g. by Google Earth). Close it and try again."
                )
            where = f"inside folder '{main_folder}'" if main_folder else "at the top level (the .kmz has no folder)"
            lines.append(f"✓ {os.path.basename(out_kmz)}: '{txt_name}' added {where} - "
                         f"{counts['good']} green ≥ {threshold:g} dBm, {counts['bad']} red < {threshold:g} dBm")
            if counts["hidden"]:
                lines.append(f"✓ Older point sets hidden (untick → tick in Google Earth to show them): "
                             f"{', '.join(counts['hidden'])}")
            if not main_folder:
                warnings_list.append("The .kmz has no main folder - points were added at the top level.")

            # 3. Open in Google Earth Pro (it flies straight to the route)
            google_earth.open_in_google_earth(out_kmz)
            lines.append("→ Opening in Google Earth Pro... When the map looks good, press ② to save the screenshot.")
            if warnings_list:
                lines += [f"⚠ {w}" for w in dict.fromkeys(warnings_list)]
            self.ge_label.config(fg="green" if not warnings_list else "#B25900", text="\n".join(lines))
        except ReportAutomationError as e:
            messagebox.showerror("Google Earth Export Error", str(e))
        except Exception as e:
            messagebox.showerror("Google Earth Export Error", f"{e}\n\nDetails:\n{traceback.format_exc()}")

    def capture_google_earth(self):
        queued = self.capture_queue[0] if self.capture_queue else None
        dt_path = self.dt_var.get().strip()
        if not dt_path and not queued:
            messagebox.showwarning("No Drive Test File", "Please select the Drive Test Excel file first.")
            return
        hwnd = google_earth.find_google_earth_window()
        if not hwnd:
            messagebox.showwarning("Google Earth Not Found", "Google Earth Pro is not open. Press ① first.")
            return
        if queued:  # multi-year: screenshot of the year currently opened in Google Earth
            out_png = queued["png"]
        else:
            folder = os.path.dirname(os.path.abspath(dt_path))
            out_png = os.path.join(self._job_output_dir(folder, create=True), f"{job_base_name(folder)}.png")
            if os.path.exists(out_png) and not messagebox.askyesno("Overwrite?",
                                                                   f"Replace the existing screenshot?\n\n{out_png}"):
                return
        google_earth.bring_to_front(hwnd)

        def grab():  # give Google Earth a moment to come to the front and redraw
            try:
                w, h = google_earth.capture_google_earth(hwnd, out_png)
                self.root.lift()
                self.ge_label.config(fg="green", text=f"✓ Screenshot saved ({w}×{h}) → {out_png}")
                if queued:
                    self.capture_queue.pop(0)
                    self._open_next_capture(after_first=True)
            except Exception as e:
                messagebox.showerror("Screenshot Error", f"{e}\n\nDetails:\n{traceback.format_exc()}")

        self.root.after(800, grab)

    # ---------- Multi-year jobs ----------
    def _open_next_capture(self, after_first: bool = False):
        """Opens the next year's .kmz of the multi-year screenshot queue in Google Earth."""
        ordinals = config.PREVIOUS_REPORT["ordinals"]
        if not self.capture_queue:
            if after_first:
                self.ge_label.config(fg="green", text=self.ge_label.cget("text") +
                                     "\n✓ All years' screenshots are done - Step 5 can now reply with one .zip per year.")
            return
        nxt = self.capture_queue[0]
        if after_first:
            messagebox.showinfo(
                "Next Year's Map",
                f"Google Earth will now open the السنة {ordinals[nxt['idx']]} map.\n\n"
                "In Google Earth's Places panel, untick (or delete) the previous year's file first, "
                "so only this year's points are visible. Then press ② again.")
        google_earth.open_in_google_earth(nxt["kmz"])
        left = len(self.capture_queue)
        self.ge_label.config(fg="#0F5C7E", text=(
            f"→ Screenshot for السنة {ordinals[nxt['idx']]} ({left} left): Google Earth is opening "
            f"{os.path.basename(nxt['kmz'])}.\n   Check the map, then press ② - it is saved to "
            f"{os.path.basename(os.path.dirname(nxt['png']))}\\{os.path.basename(nxt['png'])}"))

    def _confirm_names(self, build_checks) -> bool:
        """Shows the review window for sheet/column names that are not known yet. False = cancelled."""
        for _ in range(3):  # again after a sheet change: that sheet's columns are checked too
            try:
                guesses = find_match_guesses(build_checks())
            except Exception:
                return True  # the normal run reports any real file problem
            if not guesses:
                return True
            chosen = review_match_guesses(self.root, guesses)
            if chosen is None:
                self.status_label.config(text="Cancelled - the new sheet/column names were not confirmed.",
                                         fg="#B25900")
                return False
            for g, name in chosen:
                if g["type"] == "sheet":
                    self._set_sheet_var(g, name)
        return True

    def _set_sheet_var(self, g: dict, name: str):
        """After a sheet was confirmed in the review window, select it in Step 1 if it is the loaded file's."""
        if g["section"] == "WEEKLY_CONFIG":
            if os.path.basename(self.weekly_var.get()) in g["files"]:
                self.weekly_sheet_var.set(name)
        elif g["key"] in self.dt_sheet_vars and os.path.basename(self.dt_var.get()) in g["files"]:
            self.dt_sheet_vars[g["key"]].set(name)

    def check_years_dialog(self):
        current = self.weekly_var.get().strip() or self.dt_var.get().strip()
        initial = os.path.dirname(current) if current else config.DOWNLOAD["jobs_root"]
        folder = filedialog.askdirectory(title="Select the job folder", initialdir=initial)
        if folder:
            self.offer_multi_year(os.path.normpath(folder), auto=False)

    def offer_multi_year(self, folder: str, auto: bool = True):
        """
        Works out which report years the job folder allows and asks before making them.
        auto=True (right after a download): only asks when 2+ years can be made.
        """
        self.status_label.config(text="Checking which report years can be made...", fg="#0F5C7E")
        self.root.update_idletasks()
        try:
            plan = plan_job_years(folder)
        except Exception as e:
            self.status_label.config(text=f"Year check failed: {e}", fg="red")
            return
        text = describe_plan(plan)
        if auto and (plan["error"] or len(plan["years"]) < 2):
            if plan["warnings"] and not plan["error"]:
                self.dl_label.config(fg="#B25900", text=self.dl_label.cget("text") + "\n   Year plan:\n" +
                                     "\n".join(f"   ⚠ {w}" for w in plan["warnings"]))
            self.status_label.config(text="Job loaded - check Step 1, then generate.", fg="green")
            return
        if plan["error"] and not plan["years"]:
            messagebox.showwarning("Cannot Generate Years", text)
            self.status_label.config(text="No report year can be made from this folder.", fg="#B25900")
            return
        if not auto and plan["years"]:
            # Fill Step 1 with the newest year's files (like a download does): Step 5 finds the job folder from them
            newest = plan["years"][-1]
            self.load_weekly(newest["weekly"], dt_path=newest["dt"])

        win = tk.Toplevel(self.root)
        win.title("Report Years Found")
        win.geometry("820x480")
        win.transient(self.root)
        win.grab_set()
        n = len(plan["years"])
        tk.Label(win, text=f"{n} report year(s) can be made from the files in:\n{folder}", justify="left",
                 font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x", padx=10, pady=(8, 4))
        box = tk.Text(win, font=("Segoe UI", 9), bg="#F8F9FA", wrap="word")
        box.insert(tk.END, text + "\n\nEach year is made from the one before it (reports + .kmz). "
                                  "Screenshots are taken at the end, one year at a time.")
        box.config(state="disabled")
        box.pack(fill="both", expand=True, padx=10)
        btns = tk.Frame(win)
        btns.pack(fill="x", padx=10, pady=8)

        def go():
            win.destroy()
            self.run_multi_year(plan)

        tk.Button(btns, text="Cancel", command=win.destroy, padx=10).pack(side="right")
        tk.Button(btns, text=f"Generate {n} year(s)", command=go, padx=10, bg="#0F5C7E",
                  fg="white").pack(side="right", padx=8)

    def run_multi_year(self, plan: dict):
        ordinals = config.PREVIOUS_REPORT["ordinals"]
        word_path = self.word_var.get().strip()
        if not word_path or not os.path.isfile(word_path):
            messagebox.showwarning("No Word Template", "Please select the Word template (Step 1) first.")
            return

        def progress(text):
            self.status_label.config(text=text, fg="#0F5C7E")
            self.root.update_idletasks()

        template = self._template_choice()
        set_template(template or pick_template(plan["kpi"], plan["years"][0]["dt"] if plan["years"] else None)[0])

        def checks():  # every year's files, before anything is generated
            return [c for y in plan["years"]
                    for c in match_checks(y["weekly"], None, y["dt"], None, ge=bool(plan["kmz"]))]

        if not self._confirm_names(checks):
            return
        deliveries, delivery_notes = ({}, []) if not plan["final"] else \
            self._kpi_deliveries(os.path.basename(plan["folder"]))

        kpi, final, kmz = plan["kpi"], plan["final"], plan["kmz"]
        results, sections, failed = [], [], False
        for y in plan["years"]:
            label = f"السنة {ordinals[y['idx']]}"
            try:
                r = generate_year(plan["folder"], y, kpi, final, kmz, word_path, self.root, progress,
                                  deliveries=deliveries, template=template)
            except PermissionError as e:
                sections.append({"title": f"✗  {label}", "state": "fail", "items": [
                    ("problem", "A file is open in Word / Google Earth - close it and try again."), ("note", str(e))]})
                failed = True
                break
            except Exception as e:
                sections.append({"title": f"✗  {label}", "state": "fail", "items": [("problem", str(e))]})
                failed = True
                break
            results.append(r)
            items = [("file", os.path.basename(p)) for p in (r["kpi"], r["final"], r["kmz"], r["txt"]) if p]
            items += [("problem", p) for p in r["problems"]]
            if r.get("delivery"):
                items.append(("mail", f"KPIs received {describe_delivery(r['delivery'])} - filled in the final report"))
            if r["period_warnings"]:
                items.append(("warn", "The final report period does not match the Weekly data "
                                      "(see the Period Mismatch window)"))
            items += [("problem" if w.startswith(RED_FLAG) else "warn", w) for w in dict.fromkeys(r["warnings"])]
            items += [("note", n) for n in r["notes"]]
            if r["problems"]:
                items.append(("problem", "Stopped: the next year would be built on this one."))
                failed = True
            state = "fail" if r["problems"] else "warn" if r["period_warnings"] else "ok"
            out_dir = os.path.dirname(r["kpi"] or r["final"])
            sections.append({"title": f"{'⛔' if r['problems'] else '✓'}  {label}", "state": state,
                             "subtitle": f"📁 {os.path.basename(out_dir)}",
                             "items": items})
            if r["problems"]:
                break
            kpi, final, kmz = r["kpi"] or kpi, r["final"] or final, r["kmz"] or kmz

        footer = [("mail", n) for n in delivery_notes]
        self.capture_queue = [{"idx": r["idx"], "kmz": r["kmz"], "png": r["png"]} for r in results
                              if r["kmz"] and not r["problems"]]
        if self.capture_queue:
            footer.append(("next", f"{len(self.capture_queue)} screenshot(s): Google Earth opens the "
                                   f"السنة {ordinals[self.capture_queue[0]['idx']]} map now - check it and press ② in Step 4."))
        self.status_label.config(text="Multi-year generation " + ("stopped - see the message." if failed else "done."),
                                 fg="red" if failed else "green")
        period_issue = self._show_period_warnings(
            [(f"السنة {ordinals[r['idx']]}", w) for r in results for w in r["period_warnings"]])
        if period_issue and not failed:
            self.status_label.config(text="Multi-year generation done - but a PERIOD does not match the Weekly "
                                          "data (see the Period Mismatch window).", fg="#B25900")
        intro = ("Generation stopped - see the red block below." if failed
                 else f"{len(results)} report year(s) generated in:  {plan['folder']}")
        show_results_window(self.root, "Multi-Year Reports", sections, footer, intro)
        if self.capture_queue:
            self._open_next_capture()

    # ---------- Outlook: download a new job ----------
    def open_download_dialog(self):
        self.dl_label.config(fg="#555555", text="Reading Outlook...")
        self.root.update_idletasks()
        try:
            ol_folder = outlook_mail.get_inbox_subfolder(config.OUTLOOK["inbox_subfolder"])
            jobs = list_mail_jobs(outlook_mail.list_mails(ol_folder, config.OUTLOOK["max_emails_scanned"]))
        except outlook_mail.OutlookError as e:
            self.dl_label.config(fg="red", text=f"✗ {e}")
            messagebox.showerror("Outlook Error", str(e))
            return
        if not jobs:
            self.dl_label.config(fg="#B25900", text=f"⚠ No emails with attachments in '{ol_folder.Name}'.")
            return
        self.dl_label.config(fg="#555555", text=f"{len(jobs)} job(s) with attachments found - choose one.")

        win = tk.Toplevel(self.root)
        win.title("Download Job from Outlook")
        win.geometry("900x520")
        win.transient(self.root)
        win.grab_set()
        tk.Label(win, text=f"New folders are created in:  {jobs_month_folder()}", font=("Segoe UI", 9, "bold"),
                 anchor="w").pack(fill="x", padx=10, pady=(8, 4))

        cols = ("date", "subject", "emails", "files", "folder")
        tree = ttk.Treeview(win, columns=cols, show="headings", height=12, selectmode="browse")
        for col, title, width, anchor in (("date", "Latest email", 115, "w"), ("subject", "Subject → folder name", 420, "e"),
                                          ("emails", "Emails", 55, "center"), ("files", "Files", 45, "center"),
                                          ("folder", "Job folder", 200, "w")):
            tree.heading(col, text=title)
            tree.column(col, width=width, anchor=anchor, stretch=(col == "subject"))
        for i, job in enumerate(jobs):
            status = (f"Exists: {os.path.basename(os.path.dirname(job['existing']))}\\… (add missing)"
                      if job["existing"] else "New")
            tree.insert("", "end", iid=str(i), values=(
                f"{job['mails'][0]['received']:%d/%m/%Y %H:%M}", job["folder_name"],
                len(job["mails"]), len(job["files"]), status))
        tree.pack(fill="both", expand=True, padx=10)

        details = tk.Text(win, height=8, font=("Segoe UI", 9), bg="#F8F9FA", wrap="word")
        details.pack(fill="x", padx=10, pady=6)

        def show(_=None):
            sel = tree.selection()
            if not sel:
                return
            job = jobs[int(sel[0])]
            lines = []
            for m in job["mails"]:
                lines.append(f"✉ {m['received']:%d/%m/%Y %H:%M}  {m['subject'].strip()}  —  {m['sender']}")
                lines += [f"      • {a.FileName}" for a in outlook_mail.real_attachments(m["item"])]
            if len(job["mails"]) > 1:
                lines.append("ℹ Several emails share this subject: duplicate files are dropped (you'll be told which), "
                             "and files sharing a name get the date from inside them added to their name.")
            details.config(state="normal")
            details.delete("1.0", tk.END)
            details.insert(tk.END, "\n".join(lines))
            details.config(state="disabled")

        def download(_=None):
            sel = tree.selection()
            if not sel:
                messagebox.showwarning("No Email Selected", "Select a job first.", parent=win)
                return
            job = jobs[int(sel[0])]
            win.destroy()
            self.download_job(job)

        tree.bind("<<TreeviewSelect>>", show)
        tree.bind("<Double-1>", download)
        btns = tk.Frame(win)
        btns.pack(fill="x", padx=10, pady=(0, 10))
        tk.Button(btns, text="Cancel", command=win.destroy, padx=10).pack(side="right")
        tk.Button(btns, text="📥 Download", command=download, padx=10, bg="#0F5C7E", fg="white").pack(side="right", padx=8)
        tree.selection_set("0")
        tree.focus("0")

    def download_job(self, job: dict):
        def progress(text):
            self.dl_label.config(fg="#0F5C7E", text=text)
            self.root.update_idletasks()
        found = {"lines": [], "place": None}

        def project_for(files):
            progress("Looking up the project in the USO sheet...")
            found["lines"], found["place"] = self.lookup_project(None, job.get("subject", ""), files=files)
            return found["place"]["project"] if found["place"] else None

        try:
            res = download_job(job, progress, project_for)
            progress("Checking the job folder...")
            checks = check_job_folder(res["folder"])
        except Exception as e:
            self.dl_label.config(fg="red", text=f"✗ Download failed: {e}")
            messagebox.showerror("Download Error", f"{e}\n\nDetails:\n{traceback.format_exc()}")
            return

        head = "✓ New folder created" if res["created"] else "✓ Existing folder - only missing files added"
        lines = [f"{head}: {res['folder']}", f"   Saved {len(res['saved'])} file(s):"]
        for name in res["saved"]:
            kind, year, date = res["excel"].get(name, (None, None, None))
            when = f"{date.day}/{date.month}/{date.year}" if date is not None else f"year {year or '?'}"
            tag = f"  ← {'Drive Test' if kind == 'dt' else 'Weekly OSS (latest week)'}, {when}" if kind else ""
            lines.append(f"      • {name}{tag}")
        popup = []
        if res["duplicates"]:
            lines.append(f"   ⚠ {len(res['duplicates'])} duplicate file(s) dropped (same content as another attachment):")
            for name, received, same_as in res["duplicates"]:
                same = "" if same_as == name else f"  =  {same_as}"
                lines.append(f"      • {name}  (email {received:%d/%m/%Y %H:%M}){same}")
            popup.append(f"{len(res['duplicates'])} duplicate attachment(s) were found and skipped:\n" + "\n".join(
                f"  • {n}  (email {r:%d/%m/%Y}){'' if s == n else '  = ' + s}" for n, r, s in res["duplicates"]))
        if res.get("dated"):
            lines.append("   ✎ No year in the name - the dates inside were added:")
            lines += [f"      • {old}  →  {new}" for old, new in res["dated"]]
        if res["renamed"]:
            lines.append("   ⚠ Same file name, different content - renamed to tell them apart:")
            lines += [f"      • {old}  →  {new}" for old, new in res["renamed"]]
            popup.append("Files with the same name but different content were renamed:\n" + "\n".join(
                f"  • {old}  →  {new}" for old, new in res["renamed"]))
        if len(res["docx"]) > 2:
            lines.append(f"   ⚠ {len(res['docx'])} different .docx files in the emails (normally 2): "
                         + ", ".join(res["docx"]))
            popup.append(f"{len(res['docx'])} different Word files were found in the emails (normally there are only 2):\n"
                         + "\n".join(f"  • {n}" for n in res["docx"]))
        if res["skipped"]:
            lines.append(f"   Already in the folder (not overwritten): {len(res['skipped'])} file(s)")
        lines.append("   Folder check:")
        lines += [f"      {'✓' if ok else '✗'} {text}" for ok, text in checks]
        for kind, label in (("dt", "Drive Test"), ("weekly", "Weekly OSS")):
            versions = [d for k, _, d in res["excel"].values() if k == kind]
            if len(versions) > 1 and res["newest"].get(kind):
                dates = ", ".join(f"{d.day}/{d.month}/{d.year}" if d is not None else "?" for d in versions)
                lines.append(f"   ⚠ {len(versions)} {label} files (dates: {dates}) - loaded the one with the latest date: "
                             f"{os.path.basename(res['newest'][kind])}. Use Browse to pick another one.")
        lines += found["lines"]
        place = found["place"]
        if place and res["created"]:
            lines.append("   ✎ Folder named with the project")
        elif place:  # existing folder: add the project to its name
            progress("Adding the project to the folder name...")
            new, problem = tag_job_folder(res["folder"], place["project"])
            if problem:
                lines.append(f"   ⚠ The project was not added to the folder name: {problem}")
            elif new != res["folder"]:
                old = res["folder"]
                res["folder"] = new
                res["newest"] = {k: os.path.join(new, os.path.relpath(v, old)) for k, v in res["newest"].items()}
                lines[0] = lines[0].replace(old, new)
                lines.append(f"   ✎ Folder renamed with the project: {os.path.basename(new)}")
        missing = [text for ok, text in checks if not ok]
        warn = missing or any(line.startswith("   ⚠") for line in lines)
        self.dl_label.config(fg="#B25900" if warn else "green", text="\n".join(lines))
        if popup:
            messagebox.showwarning("Download Notes", "\n\n".join(popup))

        weekly = res["newest"].get("weekly")
        if weekly:
            dt = res["newest"].get("dt")
            if not dt:  # maybe already in the folder (not in these emails)
                try:
                    dt = find_dt_file_near(weekly)[0]
                except OSError:
                    dt = None
            no_dt = not dt and messagebox.askyesno(
                "No Drive Test File",
                f"No Drive Test file was found for this job:\n{res['folder']}\n\n"
                "Was the drive test not possible here (e.g. for security reasons)?\n\n"
                "Yes  =  make the report from the Weekly data only (…_no_kpi.docx template)\n"
                "No   =  I will browse for the Drive Test file myself")
            self.set_no_dt_mode(no_dt)
            self.load_weekly(weekly, dt_path=dt)
            if no_dt and not self.prev_report and self._template_choice() is None:
                self.ask_report_type()
            self.status_label.config(text="Job downloaded and loaded - check Step 1, then generate.", fg="green")
            self.offer_multi_year(res["folder"], auto=True)  # several years' files? offer to make them all
        else:
            messagebox.showwarning("Weekly File Not Found",
                                   "The job was downloaded, but no Weekly OSS Excel file was recognised, "
                                   "so nothing was loaded. Please browse for it manually.")

    # ---------- USO sheet: which project the job belongs to ----------
    def lookup_project(self, folder, subject: str = "", files=None) -> tuple:
        """Finds the job's USO project (asks when unsure). Returns (summary lines for the download label, place)."""
        try:
            res = find_project(folder, subject, files)
        except Exception as e:
            return [f"   ⚠ USO project lookup failed: {e}"], None
        src = f"  (from {os.path.basename(res['uso'])})" if res["uso"] else ""
        if res["status"] == "error":
            return ["   ⚠ USO project: could not read any USO file - " + "; ".join(res["problems"][:3])], None
        if res["status"] == "found":
            return [f"   📁 USO project: {describe_place(res['place'])}  ← {res['how']}{src}"], res["place"]
        place = self.pick_project(res)
        if place:
            learn_project(res["job_name"], place)
            return [f"   📁 USO project: {describe_place(place)}  ← your choice (remembered){src}"], place
        why = "several projects match" if res["status"] == "ambiguous" else "no match"
        return [f"   ⚠ USO project: not set ({why}){src}"], None

    def pick_project(self, res: dict):
        """Dialog: choose the job's place among the closest USO rows (with a search box). Returns the place or None."""
        rows, _, _ = load_uso()
        win = tk.Toplevel(self.root)
        win.title("Which USO Project?")
        win.geometry("900x460")
        win.transient(self.root)
        win.grab_set()
        intro = ("The same area name is in more than one project - choose the right one:"
                 if res["status"] == "ambiguous" else
                 "The area was not found in the USO sheet. Choose the closest place, or search another spelling:")
        tk.Label(win, text=f"{intro}\n{res['job_name']}", font=("Segoe UI", 9, "bold"), anchor="e",
                 justify="right").pack(fill="x", padx=10, pady=(8, 4))
        bar = tk.Frame(win)
        bar.pack(fill="x", padx=10)
        query = tk.StringVar(value=res["job_name"])
        cols = ("score", "project", "governorate", "village", "sheet", "codes")
        tree = ttk.Treeview(win, columns=cols, show="headings", height=14, selectmode="browse")
        for col, title, width in (("score", "Match", 55), ("project", "المشروع", 130), ("governorate", "المحافظة", 110),
                                  ("village", "القرية", 300), ("sheet", "Sheet", 150), ("codes", "Site codes", 140)):
            tree.heading(col, text=title)
            tree.column(col, width=width, anchor="center" if col == "score" else "e", stretch=(col == "village"))
        shown = []

        def fill(cands):
            shown[:] = cands[:30]
            tree.delete(*tree.get_children())
            for i, c in enumerate(shown):
                tree.insert("", "end", iid=str(i), values=(
                    f"{c['score']:.0%}", c["project"], c["governorate"], c["village"].replace("\n", " "),
                    c["sheet"], ", ".join(sorted(c["codes"])[:4])))
            if shown:
                tree.selection_set("0")

        def search(_=None):
            fill([c for c in uso_candidates(rows, [query.get()]) if c["score"] > 0])

        box = tk.Entry(bar, textvariable=query, font=("Segoe UI", 10), justify="right")
        box.pack(side="left", fill="x", expand=True)
        box.bind("<Return>", search)
        tk.Button(bar, text="🔍 Search", command=search, padx=8).pack(side="left", padx=(6, 0))
        tree.pack(fill="both", expand=True, padx=10, pady=6)
        fill(res["candidates"])

        chosen = {}

        def use(_=None):
            sel = tree.selection()
            if sel:
                chosen["place"] = shown[int(sel[0])]
                win.destroy()

        tree.bind("<Double-1>", use)
        btns = tk.Frame(win)
        btns.pack(fill="x", padx=10, pady=(0, 10))
        tk.Label(btns, text="Your choice is remembered for this job name (learned_projects.json).",
                 fg="#555555").pack(side="left")
        tk.Button(btns, text="Skip", command=win.destroy, padx=10).pack(side="right")
        tk.Button(btns, text="✓ Use Selected", command=use, padx=10, bg="#0F5C7E", fg="white").pack(side="right", padx=8)
        win.wait_window()
        return chosen.get("place")

    # ---------- Outlook ----------
    def reply_by_email(self):
        src = self.weekly_var.get().strip() or self.dt_var.get().strip()
        if not src or not os.path.isfile(src):
            messagebox.showwarning("No Job Folder", "Please select the Weekly OSS (or Drive Test) file first - "
                                                    "its folder is the job folder.")
            return
        folder = os.path.dirname(os.path.abspath(src))
        folder_name = os.path.basename(folder)
        try:
            dt = self.dt_var.get().strip()
            no_dt = no_dt_mode() or not ((dt and os.path.isfile(dt)) or find_dt_file_near(src)[0])  # ticked / no DT file
            files, notes = find_reply_attachments(folder, no_dt=no_dt)
            if no_dt and not no_dt_mode():
                notes.append("No Drive Test file in the job folder - the KMZ is attached as received, no screenshot")
            self.mail_label.config(fg="#555555", text="Searching Outlook...")
            self.root.update_idletasks()
            ol_folder = outlook_mail.get_inbox_subfolder(config.OUTLOOK["inbox_subfolder"])
            mails = outlook_mail.list_mails(ol_folder, config.OUTLOOK["max_emails_scanned"])
            mail, score, match_note, closest = find_request_email(folder_name, mails)

            if mail is None:
                near = "\n".join(f"   • {m['subject'].strip()}  ({s:.0%})" for s, m in closest) or "   (folder is empty)"
                msg = (f"No email in '{ol_folder.Name}' matches the folder name:\n   {folder_name}\n\n"
                       f"Closest subjects:\n{near}\n\nRename the folder to match the subject and try again.")
                self.mail_label.config(fg="red", text="✗ " + msg.replace("\n\n", "\n"))
                messagebox.showwarning("Email Not Found", msg)
                return

            years = find_year_deliverables(folder)
            ordinals = config.PREVIOUS_REPORT["ordinals"]
            if years:  # several report years: one .zip per year
                missing = [f"السنة {ordinals[idx]}: {label}" for idx, _, found, _ in years
                           for label, path in found.items() if not path]
                notes = [f"السنة {ordinals[idx]}: {n}" for idx, _, _, ns in years for n in ns]
                listing = "\n".join(f"   • السنة {ordinals[idx]} ({sum(1 for p in found.values() if p)} files) "
                                    f"from '{os.path.basename(d)}'" for idx, d, found, _ in years)
                if not messagebox.askyesno(
                        "Several Report Years",
                        f"This job has {len(years)} report years - each one will be attached as its own .zip:\n\n"
                        f"{listing}\n\nContinue?"):
                    self.mail_label.config(fg="#B25900", text="⚠ Cancelled.")
                    return
            else:
                missing = [label for label, path in files.items() if not path]
            if missing and not messagebox.askyesno(
                    "Missing Files",
                    "These files were not found in the job folder:\n\n" + "\n".join(f"   • {m}" for m in missing) +
                    "\n\nOpen the Reply-All anyway with the files that were found?"):
                self.mail_label.config(fg="#B25900", text="⚠ Cancelled - missing: " + ", ".join(missing))
                return

            subject = strip_mail_prefixes(mail["subject"])
            body_text = (config.OUTLOOK["reply_body"]
                         .replace("{folder_name}", job_base_name(folder)).replace("{subject}", subject))
            if years:
                zip_dir = tempfile.mkdtemp(prefix="kpi_zip_")  # Outlook copies the files when attaching
                attachments = [zip_year_folder(folder, idx, [p for p in found.values() if p], zip_dir)
                               for idx, _, found, _ in years if any(found.values())]
            else:
                attachments = [p for p in files.values() if p]
            domains = config.OUTLOOK.get("allowed_reply_domains") or ["tra.gov.eg"]  # never send outside
            opened = outlook_mail.open_reply_all(mail["item"], attachments, body_text, allowed_domains=domains)
            domain_txt = " / ".join("@" + d.lstrip("@") for d in domains)

            lines = [f"✓ Reply-All opened for: \"{mail['subject'].strip()}\"",
                     f"   from {mail['sender']} on {mail['received']:%d/%m/%Y %H:%M}  (match {score:.0%})",
                     f"   Recipients ({domain_txt} only):"]
            lines += [f"      • {k}" for k in opened["kept"]] or ["      (none)"]
            lines.append(f"   Attached {len(attachments)} file(s):")
            lines += [f"      • {os.path.basename(p)}" for p in attachments]
            warn = ([match_note] if match_note else []) + notes + ([f"Missing: {', '.join(missing)}"] if missing else [])
            if opened["removed"]:
                warn.append(f"Removed {len(opened['removed'])} recipient(s) outside {domain_txt}: "
                            + ", ".join(opened["removed"]))
            if not opened["kept"]:
                warn.append(f"No {domain_txt} recipient is left - add the recipients yourself before sending")
            if opened["removed"] or not opened["kept"]:
                messagebox.showwarning(
                    "Recipients Checked",
                    (f"Removed from the reply (not {domain_txt}):\n" + "\n".join(f"   ✗ {r}" for r in opened["removed"])
                     + "\n\n" if opened["removed"] else "")
                    + (f"Kept:\n" + "\n".join(f"   ✓ {k}" for k in opened["kept"]) if opened["kept"]
                       else f"No {domain_txt} recipient is left - add the recipients yourself before sending."))
            lines += [f"⚠ {w}" for w in warn]
            lines.append("→ Review the email in Outlook and press Send.")
            self.mail_label.config(fg="#B25900" if warn else "green", text="\n".join(lines))
        except outlook_mail.OutlookError as e:
            self.mail_label.config(fg="red", text=f"✗ {e}")
            messagebox.showerror("Outlook Error", str(e))
        except Exception as e:
            self.mail_label.config(fg="red", text=f"✗ {e}")
            messagebox.showerror("Outlook Error", f"{e}\n\nDetails:\n{traceback.format_exc()}")

    # ---------- Scrolling helpers ----------
    def _on_canvas_resize(self, event):
        self.canvas.itemconfigure(self._body_window, width=event.width)  # content follows window width
        self._update_scrollbar()

    def _update_scrollbar(self):
        """Shows the vertical scrollbar only when the content is taller than the window."""
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        needs_scroll = self.body.winfo_reqheight() > self.canvas.winfo_height()
        if needs_scroll and not self.vscroll.winfo_ismapped():
            self.vscroll.pack(side="right", fill="y", before=self.canvas)
        elif not needs_scroll and self.vscroll.winfo_ismapped():
            self.vscroll.pack_forget()
            self.canvas.yview_moveto(0)

    def _on_mousewheel(self, event):
        widget = event.widget
        # Ignore the wheel in other windows (column picker), the preview box and dropdown lists
        if not isinstance(widget, tk.Widget) or widget.winfo_toplevel() is not self.root:
            return
        if isinstance(widget, (tk.Text, tk.Listbox)) or not self.vscroll.winfo_ismapped():
            return
        self.canvas.yview_scroll(int(-event.delta / 120), "units")

    def browse_weekly(self):
        path = filedialog.askopenfilename(title="Select Weekly OSS Excel File", filetypes=[("Excel Files", "*.xlsx *.xls")])
        if path:
            self.load_weekly(path)

    def load_weekly(self, path: str, dt_path=None):
        """Loads the Weekly file, then auto-detects the DT file (or uses dt_path) and last year's reports."""
        try:
            xls = excel_file(path)
            sheets = xls.sheet_names
            self.weekly_var.set(path)
            self.weekly_combo["values"] = sheets
            matched = match_sheet(sheets, "WEEKLY_CONFIG", "sheet_name")[0]
            self.weekly_sheet_var.set(matched)
        except Exception as e:
            messagebox.showerror("File Read Error", f"Could not read sheets:\n{e}")
            return
        self.try_find_previous_report(path)  # last year's KPI report decides the report type (2G-3G / 2G-4G)
        if no_dt_mode():
            self.dt_var.set("")
            self.update_template(reload=False)
        elif dt_path and self.load_dt_file(dt_path):
            self.dt_autofill_label.config(text="✓ Downloaded", fg="green")
        else:
            self.try_autofill_dt(path)
        self.try_find_final_report(path)

    # ---------- Report type (2G-3G / 2G-4G) ----------
    def _build_dt_rows(self):
        """Step 2: one sheet selector per DT sheet of the active report type."""
        for w in self._dt_row_widgets:
            w.destroy()
        self._dt_row_widgets = []
        pad = {"padx": 8, "pady": 4}
        cfg = config.DT_CONFIG
        self.weekly_chart_label.config(text=f"Weekly OSS ({len(config.WEEKLY_CONFIG['charts'])} Charts):")
        old = {k: v.get() for k, v in self.dt_sheet_vars.items()}
        self.dt_sheet_vars, self.dt_combos = {}, {}
        for idx, (key, default_name) in enumerate(cfg["sheets"].items(), start=1):
            self.dt_sheet_vars[key] = tk.StringVar(value=old.get(key, default_name))
            lbl = tk.Label(self.sheet_frame, text=cfg.get("sheet_labels", {}).get(key, f"DT - {key}:"),
                           font=("Segoe UI", 9))
            lbl.grid(row=idx, column=0, sticky="w", **pad)
            cb = ttk.Combobox(self.sheet_frame, textvariable=self.dt_sheet_vars[key], width=44, state="readonly")
            cb.grid(row=idx, column=1, sticky="w", **pad)
            self.dt_combos[key] = cb
            self._dt_row_widgets += [lbl, cb]

    def _template_choice(self):
        """None = automatic, else the report type chosen in the selector."""
        choice = self.template_var.get()
        return choice if choice in config.TEMPLATES else None

    def toggle_no_dt(self):
        """The 'No Drive Test' tick box changed: switch the Word template (…_no_kpi.docx) and the DT field."""
        on = self.no_dt_var.get()
        set_no_dt(on)
        if on:
            self.dt_var.set("")
            self.dt_autofill_label.config(text="not needed", fg="#555555")
            self.status_label.config(text="No Drive Test: the report is made from the Weekly data only.", fg="#0F5C7E")
            self.update_template(reload=False)
        else:
            self.dt_autofill_label.config(text="")
            self.update_template(reload=False)
            weekly = self.weekly_var.get().strip()
            if weekly and os.path.isfile(weekly) and not self.dt_var.get().strip():
                self.try_autofill_dt(weekly)

    def set_no_dt_mode(self, on: bool):
        if bool(self.no_dt_var.get()) != bool(on) or no_dt_mode() != bool(on):
            self.no_dt_var.set(bool(on))
            self.toggle_no_dt()

    def ask_report_type(self):
        """Asks 2G-3G or 2G-4G (nothing to detect it from). Sets the selector. Returns the type or None."""
        win = tk.Toplevel(self.root)
        win.title("Report Type")
        win.transient(self.root)
        win.grab_set()
        tk.Label(win, text="There is no Drive Test file and no last year's KPI report to tell the report type from.\n"
                           "Which report is this?", font=("Segoe UI", 10), justify="left").pack(padx=16, pady=12)
        chosen = {}
        row = tk.Frame(win)
        row.pack(pady=(0, 12))
        for name in config.TEMPLATES:
            tk.Button(row, text=name, width=10, padx=8, bg="#0F5C7E", fg="white",
                      command=lambda n=name: (chosen.update(name=n), win.destroy())).pack(side="left", padx=6)
        tk.Button(row, text="Cancel", command=win.destroy, padx=8).pack(side="left", padx=6)
        win.wait_window()
        name = chosen.get("name")
        if name:
            self.template_var.set(name)
            self.update_template(reload=False)
        return name

    def update_template(self, dt_path=None, reload=True) -> bool:
        """
        Sets the report type (chosen, else from the KPI report's '4G' count, else from the DT file layout):
        its Weekly / DT settings, its Word template (same folder) and the Step 2 sheet selectors.
        reload: re-reads the loaded Drive Test file when the type changed. Returns True if the type changed.
        """
        choice = self._template_choice()
        if choice:
            name, why = choice, "chosen by you"
        else:
            kpi = self.prev_report["path"] if self.prev_report else None
            dt = "" if no_dt_mode() else (dt_path or self.dt_var.get().strip())
            name, why = pick_template(kpi, dt if dt and os.path.isfile(dt) else None)
            why = f"auto-selected: {why}"
        changed = set_template(name)
        word = self.word_var.get().strip()
        new_word = template_file_for(word, name) if word else word
        note, color = "", ("green" if choice is None else "#0F5C7E")
        if new_word != word:
            self.word_var.set(new_word)
            note = f"\n→ Word template switched to {os.path.basename(new_word)}"
        elif word and os.path.basename(word).lower() != template_file_name(name).lower():
            note = (f"\n⚠ {template_file_name(name)} was not found next to the Word template - "
                    f"select it in Step 1")
            color = "#B25900"
        self.template_label.config(text=f"{name}  ({why}){note}", fg=color)
        if changed:
            self._build_dt_rows()
            sheets = list(self.weekly_combo["values"] or [])
            if sheets:
                self.weekly_sheet_var.set(match_sheet(sheets, "WEEKLY_CONFIG", "sheet_name")[0])
            dt = self.dt_var.get().strip()
            if reload and dt and os.path.isfile(dt):
                self.load_dt_file(dt, decide=False)
        return changed

    # ---------- Year ordinal (Auto / manual) ----------
    def _target_idx(self):
        """None = automatic (next year), else the index of the manually chosen ordinal."""
        choice = self.ordinal_var.get()
        ordinals = config.PREVIOUS_REPORT["ordinals"]
        return ordinals.index(choice) if choice in ordinals else None

    def _want_idx(self, folder: str):
        """Output year used to pick last year's file: the chosen ordinal, else the job folder's own ordinal."""
        target = self._target_idx()
        if target is not None:
            return target
        hit = find_ordinal(os.path.basename(folder))
        return hit[1] if hit else None

    def _job_output_dir(self, job_folder: str, create: bool = False) -> str:
        """Where the Google Earth files go: the same 'Edited - السنة X' folder as this job's reports."""
        for r in (self.prev_report, self.final_report):
            if r and os.path.normcase(os.path.dirname(os.path.dirname(r["output_path"]))) == \
                    os.path.normcase(os.path.abspath(job_folder)):
                path = os.path.dirname(r["output_path"])
                break
        else:
            path = output_dir(job_folder)
        if create:
            os.makedirs(path, exist_ok=True)
        return path

    def refresh_reports(self):
        weekly = self.weekly_var.get().strip()
        if weekly and os.path.isfile(weekly):
            self.try_find_previous_report(weekly)
            self.update_template()
            self.try_find_final_report(weekly)

    # ---------- Final committee report (تقرير نهائى) ----------
    def try_find_final_report(self, weekly_path: str):
        self.final_report = None
        self.final_only_btn.config(state="disabled")
        if not getattr(config, "FINAL_REPORT", {}).get("enabled", False):
            self.final_report_label.config(text="")
            return
        folder = os.path.dirname(os.path.abspath(weekly_path))
        try:
            best, valid, reason = find_final_report(folder, want_idx=self._want_idx(folder))
        except OSError as e:
            best, valid, reason = None, [], str(e)
        if not best:
            self.final_report_label.config(fg="#B25900", text=f"⚠ Final report (نهائى) NOT found ({reason}).")
            return
        output_path, note = next_report_path(best, self._target_idx())
        self.final_report = {"path": best, "output_path": output_path, "note": note}
        msg = (f"✓ Final report found: {os.path.basename(best)}\n"
               f"     → Output: {os.path.basename(os.path.dirname(output_path))}\\{os.path.basename(output_path)}")
        if len(valid) > 1:
            msg += f"\n     ({len(valid)} final reports in folder - using the one before the output year)"
        golive = golive_info(best)
        if golive:
            hit = find_ordinal(os.path.basename(output_path))
            if hit:
                s, e = golive_period(golive, hit[1])
                msg += (f"\n     🆕 First-year job: went live on {_d(golive)} → السنة "
                        f"{config.PREVIOUS_REPORT['ordinals'][hit[1]]} = {_d(s)} → {_d(e)}")
        if note:
            msg += f"\n     ⚠ {note}"
        self.final_report_label.config(fg="#B25900" if note else "green", text=msg)
        self.final_only_btn.config(state="normal")

    def _show_period_warnings(self, items: list) -> bool:
        """Own small window for final-report periods that do not match the Weekly data. items: [(label, text)]."""
        if not items:
            return False
        gap = config.FINAL_REPORT.get("period_max_gap_days", 7)
        blocks = "\n\n".join(f"{label}\n{text}" for label, text in items)
        messagebox.showwarning(
            "Period Mismatch",
            f"The final report (نهائي) period does not match the Weekly OSS data ({gap}+ days apart):\n\n"
            f"{blocks}\n\nThe reports were still generated. Check the Weekly file (missing weeks?) "
            f"or the period written in the final report.")
        return True

    def _kpi_deliveries(self, folder_name: str):
        """{year idx: info} of the emails that delivered each year's KPIs ({} + a note if Outlook fails)."""
        self.status_label.config(text="Reading the email thread for the date the KPIs arrived...", fg="#0F5C7E")
        self.root.update_idletasks()
        try:
            ol_folder = outlook_mail.get_inbox_subfolder(config.OUTLOOK["inbox_subfolder"])
            mails = outlook_mail.list_mails(ol_folder, config.OUTLOOK["max_emails_scanned"])
            return find_kpi_delivery_dates(folder_name, mails)
        except Exception as e:
            return {}, [f"Could not read Outlook for the KPI email date ({e}) - the request dates were left highlighted"]

    def _run_final_report(self) -> str:
        """Generates the EDITED final report. Returns a summary for the completion message ('' if none)."""
        fr = self.final_report
        self.period_warnings = []  # shown in their own window by the caller
        if not fr or not os.path.isfile(fr["path"]):
            return ""
        try:
            hit = find_ordinal(os.path.basename(fr["output_path"]))
            out_idx = hit[1] if hit else report_ordinal(fr["path"])[0]
            if not hit and out_idx is not None:
                out_idx += 1  # name without a year: last year's (text) ordinal + 1
            if self._target_idx() is not None:
                out_idx = self._target_idx()
            job_folder = os.path.dirname(os.path.abspath(self.weekly_var.get().strip() or fr["path"]))
            deliveries, delivery_notes = self._kpi_deliveries(os.path.basename(job_folder))
            res = generate_final_report(fr["path"], fr["output_path"], self._target_idx(),
                                        delivery=deliveries.get(out_idx) if out_idx is not None else None,
                                        dt_path=self.dt_var.get().strip() or None, no_dt=no_dt_mode())
            res["warnings"] += delivery_notes
            saved, problems, notes = secure_report_folder(fr["output_path"])
            fr["saved_path"] = saved
            weekly = self.weekly_var.get().strip()
            period_text = ""
            if weekly and os.path.isfile(weekly):
                wk = excel_details(weekly)
                self.period_warnings = [(os.path.basename(saved), w)
                                        for w in check_period_vs_weekly(saved, wk["start"], wk["date"])]
                if self.period_warnings:
                    period_text = "\n⚠ The period does not match the Weekly data (see the Period Mismatch window)"
            text = (f"Final report (نهائى) saved to:\n{saved}{period_text}\n{describe_final_result(res)}\n"
                    f"{describe_ordinal_check(problems, notes)}")
            return ("⛔ " if problems else "") + text
        except PermissionError:
            return f"✗ Final report NOT saved - the file is open in Word, close it and try again:\n{fr['output_path']}"
        except Exception as e:
            return f"✗ Final report failed: {e}"

    def generate_final_only(self):
        fr = self.final_report
        if not fr:
            return
        if os.path.exists(fr["output_path"]) and not messagebox.askyesno(
                "File Already Exists", f"This file already exists:\n\n{fr['output_path']}\n\nOverwrite it?"):
            return
        summary = self._run_final_report()
        ok = not summary.startswith(("✗", "⛔"))
        period_issue = self._show_period_warnings(self.period_warnings)
        self.status_label.config(text="Final report failed / year check failed." if not ok else
                                 "Final report generated - but the PERIOD does not match the Weekly data." if period_issue
                                 else "Final report generated.",
                                 fg="red" if not ok else "#B25900" if period_issue else "green")
        (messagebox.showinfo if ok else messagebox.showerror)("Final Report (نهائى)", summary)

    def try_find_previous_report(self, weekly_path: str):
        """Searches the Weekly file's folder for last year's 'مؤشرات الجودة' report containing the anchor phrase."""
        self.prev_report = None
        if not getattr(config, "PREVIOUS_REPORT", {}).get("enabled", False):
            self.prev_report_label.config(text="")
            return

        folder = os.path.dirname(os.path.abspath(weekly_path))
        try:
            best, valid, n_name_hits = find_previous_report(folder, exclude_paths=[self.word_var.get().strip()],
                                                            want_idx=self._want_idx(folder))
        except OSError:
            best, valid, n_name_hits = None, [], 0

        if not best:
            reason = ("no .docx with 'مؤشرات الجودة' in its name" if n_name_hits == 0
                      else f"{n_name_hits} file(s) named 'مؤشرات الجودة' found, but none contain the anchor phrase")
            self.prev_report_label.config(
                fg="#B25900",
                text=f"⚠ Previous report NOT found ({reason}). Output will be a new file from the template."
            )
            return

        output_path, note = next_report_path(best, self._target_idx())
        self.prev_report = {"path": best, "output_path": output_path, "note": note}
        msg = (f"✓ Previous report found: {os.path.basename(best)}\n"
               f"     → Output will be a copy of it: {os.path.basename(os.path.dirname(output_path))}\\"
               f"{os.path.basename(output_path)}")
        if len(valid) > 1:
            msg += f"\n     ({len(valid)} matching reports in folder - using the one before the output year)"
        if note:
            msg += f"\n     ⚠ {note}"

        # Scan the text that will be kept (up to the anchor phrase) for year ordinals
        try:
            doc = Document(best)
            text_hits = find_text_ordinals(doc, stop_after=kept_part_end(doc),
                                           target_idx=self._target_idx())
        except Exception:
            text_hits = []
        if text_hits:
            n_change = sum(1 for h in text_hits if h["new"])
            msg += f"\n     ✎ Year word(s) inside the report: {n_change} will be incremented"
            for line in describe_text_ordinals(text_hits)[:4]:
                msg += f"\n          {line}"
            if len(text_hits) > 4:
                msg += f"\n          ... and {len(text_hits) - 4} more"
        else:
            msg += "\n     (No year ordinal found inside the report text)"
        needs_check = note or any(not h["new"] for h in text_hits)
        self.prev_report_label.config(fg="#B25900" if needs_check else "green", text=msg)
        self.update_template(reload=False)

    def try_autofill_dt(self, weekly_path: str):
        """Searches the Weekly file's folder for the Drive Test file and loads it if it validates."""
        self.status_label.config(text="Searching folder for the Drive Test report...", fg="#0F5C7E")
        self.root.update_idletasks()
        try:
            dt_path, n_candidates = find_dt_file_near(weekly_path)
        except OSError:
            dt_path, n_candidates = None, 0

        if not dt_path:
            self.dt_autofill_label.config(text="")
            msg = ("No other Excel files found next to the Weekly report." if n_candidates == 0
                   else f"Checked {n_candidates} Excel file(s) in the folder - none look like a Drive Test report.")
            self.status_label.config(text=msg + " Please browse for it manually.", fg="#B25900")
            return

        if self.load_dt_file(dt_path):
            self.dt_autofill_label.config(text="✓ Autofilled")
            self.status_label.config(
                text=f"Drive Test report autofilled: {os.path.basename(dt_path)}", fg="green"
            )

    def browse_dt(self):
        path = filedialog.askopenfilename(title="Select Drive Test Excel File", filetypes=[("Excel Files", "*.xlsx *.xls")])
        if not path:
            return
        self.dt_autofill_label.config(text="")
        self.set_no_dt_mode(False)
        self.load_dt_file(path)

    def load_dt_file(self, path: str, decide=True) -> bool:
        """Loads a Drive Test file into the UI and live-previews its metrics. Returns True on success."""
        try:
            xls = excel_file(path)
            sheets = xls.sheet_names
            self.dt_var.set(path)
            if decide:
                self.update_template(dt_path=path, reload=False)
            for key, cb in self.dt_combos.items():
                cb["values"] = sheets
                matched = match_sheet(sheets, "DT_CONFIG", key)[0]
                self.dt_sheet_vars[key].set(matched)

            selected_sheets = {k: v.get() for k, v in self.dt_sheet_vars.items()}
            warnings_list = []
            metrics = extract_dt_metrics(path, selected_sheets, warnings_list, parent_root=self.root)

            for key, sheet in selected_sheets.items():  # the 2G-4G reader may have used another sheet
                if self.dt_sheet_vars[key].get() != sheet:
                    self.dt_sheet_vars[key].set(sheet)
            flags = [w for w in dict.fromkeys(warnings_list) if w.startswith(RED_FLAG)]
            warnings_list = [w for w in warnings_list if not w.startswith(RED_FLAG)]
            preview_str = "".join(f"{f}\n" for f in flags) + ("\n" if flags else "") + describe_dt_metrics(metrics)
            if warnings_list:
                unique_warnings = list(dict.fromkeys(warnings_list))
                preview_str += "\n\n⚠ PLEASE CHECK (guessed columns / sheets - you confirm them when you generate):\n" + "\n".join(f"  - {w}" for w in unique_warnings)

            self.preview_text.config(state="normal")
            self.preview_text.delete("1.0", tk.END)
            self.preview_text.insert(tk.END, preview_str)
            self.preview_text.config(state="disabled")

            if flags:
                self.status_label.config(text=f"🚩 RED FLAG - {len(flags)} call rate(s) above "
                                              f"{config.DT_CONFIG['thresholds'].get('red_flag_pct', 10):g}%, see Step 3",
                                         fg="red")
            elif warnings_list:
                self.status_label.config(text=f"Loaded with {len(set(warnings_list))} column fallback notice(s).", fg="#B25900")
            else:
                self.status_label.config(text="Drive Test report loaded and live-previewed successfully.", fg="#0F5C7E")
            return True

        except ReportAutomationError as e:
            messagebox.showerror("Data / Configuration Error", str(e))
        except Exception as e:
            messagebox.showerror("File Read Error", f"Could not read Drive Test sheets:\n{e}")
        return False

    def browse_word(self):
        current = self.word_var.get().strip()
        initial_dir = os.path.dirname(current) if current and os.path.isdir(os.path.dirname(current)) else None
        path = filedialog.askopenfilename(
            title="Select Word Template File",
            filetypes=[("Word Documents", "*.docx")],
            initialdir=initial_dir
        )
        if path:
            self.word_var.set(path)
            save_user_setting("word_template_path", path)

    def run_pipeline(self):
        weekly_path = self.weekly_var.get().strip()
        dt_path = self.dt_var.get().strip()
        word_path = self.word_var.get().strip()

        no_dt = no_dt_mode()
        if no_dt:
            dt_path = ""
        if not weekly_path or not word_path or not (dt_path or no_dt):
            messagebox.showwarning("Missing Files", "Please select the Weekly OSS file, the Drive Test file (or tick "
                                                    "'No Drive Test') and the Word template before running.")
            return
        if no_dt:
            if not self.prev_report and self._template_choice() is None and not self.ask_report_type():
                return
            word_path = self.word_var.get().strip()
            if os.path.basename(word_path).lower() != template_file_name(active_template()).lower():
                messagebox.showerror("No Drive Test Template",
                                     f"No Drive Test needs the template {template_file_name(active_template())} "
                                     f"(next to the other templates), but Step 1 has:\n{word_path}")
                return

        if not self._confirm_names(lambda: match_checks(
                weekly_path, self.weekly_sheet_var.get(), dt_path or None,
                {k: v.get() for k, v in self.dt_sheet_vars.items()})):
            return
        selected_weekly_sheet = self.weekly_sheet_var.get()
        selected_dt_sheets = {k: v.get() for k, v in self.dt_sheet_vars.items()}

        prev = self.prev_report if (self.prev_report and os.path.isfile(self.prev_report["path"])) else None
        if prev:
            output_path = prev["output_path"]
            if os.path.exists(output_path) and not messagebox.askyesno(
                "File Already Exists",
                f"This file already exists:\n\n{output_path}\n\nOverwrite it?"
            ):
                return
        else:
            output_path = build_output_path(word_path, dt_path or weekly_path)

        # Final committee report (independent of the Excel data) - generated first, reported at the end
        fr = self.final_report if (self.final_report and os.path.isfile(self.final_report["path"])) else None
        final_note = ""
        self.period_warnings = []
        if fr:
            fr.pop("saved_path", None)
        if fr and (not os.path.exists(fr["output_path"]) or messagebox.askyesno(
                "File Already Exists", f"This file already exists:\n\n{fr['output_path']}\n\nOverwrite it?")):
            self.status_label.config(text="Updating the final report (نهائى)...", fg="#0F5C7E")
            self.root.update_idletasks()
            final_note = "\n\n" + self._run_final_report()

        warnings_list = []

        try:
            self.status_label.config(text=f"Generating {len(config.WEEKLY_CONFIG['charts'])} styled OSS charts "
                                          f"({active_template()})...", fg="#0F5C7E")
            self.root.update_idletasks()
            image_map = generate_weekly_charts(weekly_path, selected_weekly_sheet, warnings_list, parent_root=self.root)

            if no_dt:
                text_map = {}  # the …_no_kpi template has no drive test placeholders
            else:
                self.status_label.config(text="Extracting Drive Test metrics...", fg="#0F5C7E")
                self.root.update_idletasks()
                text_map = extract_dt_metrics(dt_path, selected_dt_sheets, warnings_list, parent_root=self.root)

            self.status_label.config(text="Populating Word template...", fg="#0F5C7E")
            self.root.update_idletasks()
            year_changes = []
            if prev:
                filled = fill_template(word_path, text_map, image_map)
                year_changes = merge_into_previous_report(prev["path"], output_path, filled, warnings_list,
                                                          target_idx=self._target_idx(), no_dt=no_dt)
            else:
                populate_word_template(word_path, output_path, text_map, image_map)
            # Year safety check: file name = text = 'Edited - السنة X' folder (wrong reports are moved out)
            output_path, problems, notes = secure_report_folder(output_path)
            final_saved = fr.get("saved_path") if fr else None
            if final_saved and os.path.exists(final_saved) and not problems and \
                    os.path.normcase(os.path.dirname(final_saved)) != os.path.normcase(os.path.dirname(output_path)):
                problems.append("The KPI report and the final report (نهائى) ended up in different folders:\n"
                                f"   {os.path.dirname(output_path)}\n   {os.path.dirname(final_saved)}")

            unique_warnings = [w for w in dict.fromkeys(warnings_list) if not w.startswith(RED_FLAG)]
            warn_on_fallback = getattr(config, "COLUMN_MATCHING", {}).get("warn_on_fallback", True)
            kpi_items = file_items(output_path)
            if year_changes:
                kpi_items.append(("label", "Changes inside the report:"))
                kpi_items += [("warn", c[1:].strip()) if c.startswith("⚠") else ("change", c) for c in year_changes]
            elif prev:
                kpi_items.append(("note", "No year words were changed inside the report text"))
            kpi_items += result_items(describe_ordinal_check(problems, notes))
            if unique_warnings and warn_on_fallback:
                kpi_items.append(("label", f"Guessed sheets / columns - please check ({len(unique_warnings)}):"))
                kpi_items += [("warn", w) for w in unique_warnings]
            title = "KPI report" + ("  (Weekly data only - no drive test)" if no_dt else "")
            sections = [{"title": title, "state": items_state(kpi_items), "items": kpi_items}]
            if final_note.strip():
                fin = [it for it in result_items(final_note) if not (it[0] == "label" and "saved to" in it[1])]
                sections.append({"title": "Final report (نهائى)", "state": items_state(fin), "items": fin})
            failed = any(sec["state"] == "fail" for sec in sections)

            if failed:
                self.status_label.config(text="Generated - but the YEAR CHECK FAILED, see the message.", fg="red")
                show_results_window(self.root, "Year Check Failed", sections,
                                    intro="⛔  Report generated - but the YEAR CHECK FAILED (red lines below)")
                return

            flags = [w for w in dict.fromkeys(warnings_list) if w.startswith(RED_FLAG)]
            if flags:
                messagebox.showerror("🚩 RED FLAG - Drive Test calls",
                                     "\n\n".join(flags) + "\n\nThe report was generated - check these numbers.")
            period_issue = self._show_period_warnings(self.period_warnings if fr else [])

            n_warn = sum(1 for sec in sections for k, _ in sec["items"] if k == "warn")
            if n_warn:
                self.status_label.config(text=f"Generated - {n_warn} thing(s) to check, see the red lines.", fg="#B25900")
                intro = f"✓  Report generated  -  ⚠ {n_warn} thing(s) to check (in red)"
            elif period_issue:
                self.status_label.config(text="Generated - but the final report PERIOD does not match the Weekly data.",
                                         fg="#B25900")
                intro = "✓  Report generated  -  the final report period does not match the Weekly data"
            else:
                self.status_label.config(text="Success! Report generated.", fg="green")
                intro = "✓  Report successfully generated"
            show_results_window(self.root, "Report Complete", sections, intro=intro)

        except ReportAutomationError as e:
            self.status_label.config(text="Failed: Data validation error.", fg="red")
            messagebox.showerror("Data / Configuration Error", f"{e}{final_note}")
        except Exception as e:
            self.status_label.config(text="Failed: Unexpected error.", fg="red")
            messagebox.showerror("Unexpected Error", f"{str(e)}\n\nDetails:\n{traceback.format_exc()}{final_note}")


if __name__ == "__main__":
    root = tk.Tk()
    app = TelecomReportGUI(root)
    root.mainloop()