# UI Redesign Plan: tkinter → PySide6 (branch `ui-redesign`)

## Context
- App: "Telecom Performance Report Generator" (`main.py` ≈ 7,800 lines, plus `config.py`, `outlook_mail.py`,
  `google_earth.py`). It is about 99% complete feature-wise; the goal now is a **modern, polished UI**.
- The current tkinter UI works but looks dated (year-2000 style). The user wants rounded cards and borders,
  gradient title bars, shadows and a modern dashboard feel.
- Decision: **PySide6** (official Qt; LGPL licence, friendlier than PyQt6's GPL). Same API as PyQt6.
- All work happens on branch **`ui-redesign`**. `master` keeps the working tkinter app. Merge only when the new
  UI does everything the old one does.
- Python venv: `.venv\Scripts\python.exe` (Windows, Python 3.13). Run scripts with `PYTHONIOENCODING=utf-8`.
  Files use LF line endings. The display is at 125% scaling (120 DPI).
- The user communicates in English; file names and report content are Arabic. Use they/them for the user.

## Why PySide6 (what it must give us)
1. QSS styling: `border-radius`, `qlineargradient` backgrounds, hover states, plus `QGraphicsDropShadowEffect`.
2. Correct Arabic / English mixed text (bidi). The tkinter app needs invisible LRM marks (`ltr_text()`) to keep
   «old» → «new» in order; Qt should render it right without them.
3. Long jobs in a worker thread (`QThread` / `QRunnable`). The tkinter app freezes during generation and
   downloads.
4. Native high-DPI support.

## Design direction
- **Layout:** a left **sidebar** with the steps, each with a status icon (✓ done / ⚠ check / • pending):
  Download (Outlook) → Files → Sheets → Metrics → Google Earth Map → Generate → Reply.
  The main area shows the selected step as **rounded cards**, not one long scrolling page.
- **Header bar** (gradient, deep teal → blue): job name, USO project, and a large **Report year badge**
  (e.g. "السنة الأولى · 29/4/2025 → 28/4/2026"), always visible.
- **Theme:** light. Primary colour teal `#0F5C7E`. Font Segoe UI Variable. Corner radius 10–12 px, soft
  shadows, generous spacing. Inspiration: Windows 11 Settings, Linear, Notion, modern admin dashboards.
- **Keep the existing colour rules** (from `_RESULT_STYLES` / `_HEADER_COLORS` in `main.py`):
  - ok / green `#1E7B34` / `#0F7B3F`
  - warn / red `#C62828` on `#FDECEA`
  - problem: white on `#C62828`
  - caution / yellow (minor, e.g. drive test dates 1–2 days apart) `#7A5C00` on `#FFF6CC`
  - orange "check" `#B25900`
  - info / blue `#0F5C7E`
  - note / grey `#6B6B6B`
  - 🚩 RED FLAG lines = problem
- **Results and metrics:** cards with a coloured left strip per severity. Threshold checks shown as pass/fail
  tiles (big value, limit underneath).
- **Progress:** a slim animated bar inside the window (no pop-up), with the step text.

## Screens to cover (inventory of the current app)
Main window steps (`class TelecomReportGUI`, ≈ line 5912):

| Step | Content |
|---|---|
| 0 Download | Outlook job list, download result report |
| 1 Files | Weekly / DT / Word template; previous + final report notices; Report year banner; output year; report type; No-DT tick box |
| 2 Sheets | Weekly sheet + DT sheet selectors |
| 3 Metrics | Live metrics + the big metrics window |
| 4 Google Earth | Map export / screenshot; custom map window |
| 5 Reply | Outlook Reply-All |
| Generate | Generate button, Show Last Summary, Generate نهائى only |

Dialogs (tkinter `Toplevel`s; `messagebox` / `filedialog` ≈ 62 uses):
- Download Job from Outlook
- Report Years Found
- Multi-Year Reports / Report Complete (results window, `show_results_window`)
- Period Mismatch
- Which USO Project?
- Report Type
- Column Mapping Required (`resolve_columns`)
- Confirm New Sheet / Column Names (`review_match_guesses`)
- Drive Test Anomaly - Call Events Logged Twice (`choose_call_counting`)
- Custom Google Earth Map (`class CustomMapWindow`)
- Drive Test metrics window (`show_metrics_window`)
- Progress window

## Architecture notes for the real port (phase 2+)
- The logic is module-level functions in `main.py`. Keep them; **do not change report logic**.
- Coupling to tkinter:
  - About 8 logic functions take `parent_root` and open dialogs mid-way:
    - `resolve_columns`
    - `review_match_guesses`
    - `choose_call_counting`
    - `generate_weekly_charts`
    - `extract_dt_metrics*`
    - `extract_2g_points`
  - Plan: a small "UI callbacks" interface (ask_column, ask_choice, confirm…) with a tkinter implementation
    and a Qt implementation, so the same logic serves both UIs. Calls coming from the worker thread must
    reach the GUI thread through signals, blocking until the user answers.
- Suggested structure: `ui_qt/` package (`app.py`, `theme.qss`, `widgets/` for cards, badge, sidebar,
  results view), started with `python -m ui_qt.app`. Leave `main.py`'s tkinter UI intact until the merge.
- Keep: the security rule that Reply-All To/CC only ever contains `@tra.gov.eg` (`allowed_reply_domains`,
  `reply_to_only`) - unchanged, it lives in `outlook_mail.py`.

## Phase 1: look-only prototype (the FIRST task)
- `pip install PySide6` into `.venv`.
- Build `ui_qt/prototype.py`: the new main window with **sample data, no logic connected**. Show:
  - the sidebar with step statuses
  - the gradient header with the Report year badge
  - the Files step as cards (with the previous / final report notices, styled)
  - a Metrics card grid (pass/fail tiles, e.g. drops 0.00% ✓ ≤ 2%, DL 25.54 Mbps ✓ ≥ 7)
  - a results card list with ok / warn / caution / problem examples
  - the progress bar
  - Arabic sample strings, e.g. «تقرير نهائي ابو لهو الجنوبى (السنة الأولى)_EDITED.docx», السنة الأولى
- Take screenshots (e.g. `QWidget.grab().save(...)` into the scratchpad) and show them to the user for
  feedback. Iterate on the look before porting anything.
- Commit the prototype on `ui-redesign` only when the user approves.

## Phase 2+ (after the look is approved)
Port screen by screen, wiring the existing logic. Then add the worker thread for generation and downloads,
then the dialogs. Test each against real job folders (`config.DOWNLOAD["jobs_root"]`, read-only; copy files to
the scratchpad before anything renames or writes). Merge to `master` when everything works.
