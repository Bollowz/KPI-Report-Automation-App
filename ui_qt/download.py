"""
Download step logic (tkinter Step 0): a new job from Outlook (open_download_dialog / download_job /
lookup_project), the multi-year check (check_years_dialog / offer_multi_year / run_multi_year) and the multi-year
screenshot queue (_open_next_capture).

Everything here runs in ONE worker thread per button: Outlook's mail objects belong to the thread that read them,
so the reading, the questions (asked in the window through job.ui, with plain text only) and the download all
happen in the same thread. Same rules and texts as the tkinter app; main.py's functions do the work.
"""
import os
import traceback

import config
import google_earth
import main as core
import outlook_mail

from . import job as jobs
from .job import Job, Notice, Progress, _ask


# ---------- Outlook -> job folder ----------
def mail_job_rows(mail_jobs: list) -> list:
    """The job list for the picker as plain text (the attachment names are read here, in the worker thread)."""
    rows = []
    for j in mail_jobs:
        details = []
        for m in j["mails"]:
            where = " + ".join(m.get("folders") or [m.get("folder", "?")])
            details.append(("mail", f"✉ {m['received']:%d/%m/%Y %H:%M}  {m['subject'].strip()}  —  {m['sender']}"
                                    f"     📁 {where}"))
            details += [("file", f"• {a.FileName}") for a in outlook_mail.real_attachments(m["item"])]
        if len(j["mails"]) > 1:
            details.append(("note", "ℹ Several emails share this subject: duplicate files are dropped (you'll be told "
                                    "which), and files sharing a name get the date from inside them added to their "
                                    "name."))
        rows.append({"date": f"{j['mails'][0]['received']:%d/%m/%Y %H:%M}", "subject": j["folder_name"],
                     "mailfolder": core.job_mail_folders(j), "emails": len(j["mails"]), "files": len(j["files"]),
                     "folder": (f"Exists: {os.path.basename(os.path.dirname(j['existing']))}\\… (add missing)"
                                if j["existing"] else "New"),
                     "details": details})
    return rows


def download_from_outlook(job: Job):
    """tkinter open_download_dialog: reads Outlook, asks which job, then downloads it (download_job)."""
    job.dl_report, job.dl_result = None, None  # tkinter hid the last download report
    job.dl_message = ("Reading Outlook...", "")
    _ask(job, "progress", "Reading Outlook...", None)
    try:
        mails, labels = core.read_outlook_mails()
        mail_jobs = core.list_mail_jobs(mails)
    except outlook_mail.OutlookError as e:
        job.dl_message = (f"✗ {e}", "bad")
        job.status = ("Outlook error.", "warn")
        _ask(job, "show_error", "Outlook Error", str(e))
        return
    if not mail_jobs:
        job.dl_message = (f"⚠ No emails with attachments in {' / '.join(labels)}.", "warn")
        return
    job.dl_message = (f"{len(mail_jobs)} job(s) with attachments found - choose one.", "")
    i = _ask(job, "ask_pick_job", mail_job_rows(mail_jobs), labels, core.jobs_month_folder())
    if i is None:
        return
    download_job(job, mail_jobs[i])


def lookup_project(job: Job, folder, subject: str = "", files=None) -> tuple:
    """tkinter lookup_project: the job's USO project (asks when unsure). Returns (report lines, place)."""
    try:
        res = core.find_project(folder, subject, files)
    except Exception as e:
        return [f"   ⚠ USO project lookup failed: {e}"], None
    src = f"  (from {os.path.basename(res['uso'])})" if res["uso"] else ""
    if res["status"] == "error":
        return ["   ⚠ USO project: could not read any USO file - " + "; ".join(res["problems"][:3])], None
    if res["status"] == "found":
        return [f"   📁 USO project: {core.describe_place(res['place'])}  ← {res['how']}{src}"], res["place"]
    rows, _, _ = core.load_uso()
    place = _ask(job, "ask_project", res, rows)
    if place:
        core.learn_project(res["job_name"], place)
        return [f"   📁 USO project: {core.describe_place(place)}  ← your choice (remembered){src}"], place
    why = "several projects match" if res["status"] == "ambiguous" else "no match"
    return [f"   ⚠ USO project: not set ({why}){src}"], None


def download_job(job: Job, mail_job: dict):
    """tkinter download_job: the attachments -> the job folder, the report lines, then the job is loaded."""
    prog = Progress(job, f"Downloading: {mail_job.get('folder_name', '')[:60]}")

    def progress(text, value=None):
        job.dl_message = (text, "")
        prog.step(text, value)
    found = {"lines": [], "place": None}

    def project_for(files):
        progress("Looking up the project in the USO sheet...", 0.72)
        found["lines"], found["place"] = lookup_project(job, None, mail_job.get("subject", ""), files=files)
        return found["place"]["project"] if found["place"] else None

    try:
        res = core.download_job(mail_job, progress, project_for)
        progress("Checking the job folder...", 0.9)
        checks = core.check_job_folder(res["folder"])
    except Exception as e:
        job.dl_message = (f"✗ Download failed: {e}", "bad")
        job.status = ("Download failed.", "warn")
        _ask(job, "show_error", "Download Error", f"{e}\n\nDetails:\n{traceback.format_exc()}")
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
        lines.append("   ✎ Dates added to the file names (Drive Test: its drive day(s); Weekly: its years):")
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
        progress("Adding the project to the folder name...", 0.95)
        new, problem = core.tag_job_folder(res["folder"], place["project"])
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
    prog.step("Done", 1.0)
    job.dl_message = (f"Downloaded: {mail_job.get('folder_name', '')}"
                      + ("   -   ⚠ some things to check (orange)" if warn else "   ✓"), "warn" if warn else "out")
    job.dl_report = lines
    if popup:
        _ask(job, "show_warning", "Download Notes", "\n\n".join(popup))

    weekly = res["newest"].get("weekly")
    if weekly:
        dt = res["newest"].get("dt")
        if not dt:  # maybe already in the folder (not in these emails)
            try:
                dt = core.find_dt_file_near(weekly)[0]
            except OSError:
                dt = None
        no_dt = not dt and bool(_ask(
            job, "ask_yes_no", "No Drive Test File",
            f"No Drive Test file was found for this job:\n{res['folder']}\n\n"
            "Was the drive test not possible here (e.g. for security reasons)?\n\n"
            "Yes  =  make the report from the Weekly data only (…_no_kpi.docx template)\n"
            "No   =  I will browse for the Drive Test file myself", default=False))
        if core.no_dt_mode() != no_dt:
            jobs.set_no_dt(job, no_dt)
        jobs.load_weekly(job, weekly, dt_path=dt)
        if no_dt and not job.prev_report and job.template_choice is None:
            name = _ask(job, "ask_report_type")
            if name:
                job.template_choice = name
                jobs.update_template(job, reload=False)
        job.status = ("Job downloaded and loaded - check Step 1, then generate.", "ok")
        offer_multi_year(job, res["folder"], auto=True)  # several years' files? offer to make them all
    else:
        _ask(job, "show_warning", "Weekly File Not Found",
             "The job was downloaded, but no Weekly OSS Excel file was recognised, so nothing was loaded. "
             "Please browse for it manually.")


# ---------- Multi-year jobs ----------
def check_years(job: Job, folder: str):
    """tkinter check_years_dialog (after the folder was chosen)."""
    job.dl_result = None
    offer_multi_year(job, folder, auto=False)


def offer_multi_year(job: Job, folder: str, auto: bool = True):
    """
    tkinter offer_multi_year: which report years the job folder allows; asks before making them.
    auto=True (right after a download): only asks when 2+ years can be made.
    """
    _ask(job, "progress", "Checking which report years can be made...", None)
    try:
        plan = core.plan_job_years(folder)
    except Exception as e:
        job.status = (f"Year check failed: {e}", "warn")
        return
    text = core.describe_plan(plan)
    if auto and (plan["error"] or len(plan["years"]) < 2):
        if plan["warnings"] and not plan["error"]:
            job.dl_report = (job.dl_report or []) + ["   ⚠ Year plan:"] + [f"      ⚠ {w}" for w in plan["warnings"]]
        job.status = ("Job loaded - check Step 1, then generate.", "ok")
        return
    if plan["error"] and not plan["years"]:
        _ask(job, "show_warning", "Cannot Generate Years", text)
        job.status = ("No report year can be made from this folder.", "check")
        return
    if not auto and plan["years"]:
        # Fill Step 1 with the newest year's files (like a download does): Step 5 finds the job folder from them
        newest = plan["years"][-1]
        jobs.load_weekly(job, newest["weekly"], dt_path=newest["dt"])
    if _ask(job, "ask_years", plan, text, folder, default=False):
        run_multi_year(job, plan)


def run_multi_year(job: Job, plan: dict):
    """tkinter run_multi_year: every planned year, each from the one before; results + screenshot queue."""
    ordinals = config.PREVIOUS_REPORT["ordinals"]
    word_path = job.word.strip()
    if not word_path or not os.path.isfile(word_path):
        _ask(job, "show_warning", "No Word Template", "Please select the Word template (Step 1) first.")
        return

    prog = {"w": None, "lo": 0.0, "hi": 1.0}

    def progress(text):
        _ask(job, "progress", text, None)
        if prog["w"]:  # each step moves the bar a little inside the current year's share
            w = prog["w"]
            w.step(text, min(prog["hi"] - 0.01, w.value + (prog["hi"] - prog["lo"]) * 0.08))

    template = job.template_choice
    core.set_template(template or core.pick_template(plan["kpi"], plan["years"][0]["dt"] if plan["years"] else None)[0])

    def checks():  # every year's files, before anything is generated
        return [c for y in plan["years"]
                for c in core.match_checks(y["weekly"], None, y["dt"], None, ge=bool(plan["kmz"]))]

    if not jobs.confirm_names(job, checks):
        return
    deliveries, delivery_notes = ({}, []) if not plan["final"] else \
        jobs._kpi_deliveries(job, os.path.basename(plan["folder"]))

    kpi, final, kmz = plan["kpi"], plan["final"], plan["kmz"]
    results, sections, failed = [], [], False
    n_years = len(plan["years"])
    prog["w"] = Progress(job, f"Generating {n_years} report year(s)")
    for i_year, y in enumerate(plan["years"]):
        label = f"السنة {ordinals[y['idx']]}"
        prog["lo"], prog["hi"] = i_year / n_years, (i_year + 1) / n_years
        prog["w"].step(f"{label}: starting ({i_year + 1} of {n_years})", prog["lo"])
        try:
            r = core.generate_year(plan["folder"], y, kpi, final, kmz, word_path, job.ui, progress,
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
            items.append(("mail", f"KPIs received {core.describe_delivery(r['delivery'])} - filled in the final report"))
        if r["period_warnings"]:
            items.append(("warn", "The final report period does not match the Weekly data "
                                  "(see the Period Mismatch window)"))
        items += [core.warning_item(w) for w in dict.fromkeys(r["warnings"])]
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

    prog["w"].step("Done", 1.0)
    prog["w"] = None
    footer = [("mail", n) for n in delivery_notes]
    job.capture_queue = [{"idx": r["idx"], "kmz": r["kmz"], "png": r["png"]} for r in results
                         if r["kmz"] and not r["problems"]]
    if job.capture_queue:
        footer.append(("next", f"{len(job.capture_queue)} screenshot(s): Google Earth opens the "
                               f"السنة {ordinals[job.capture_queue[0]['idx']]} map now - check it and press ② in Step 4."))
    job.status = ("Multi-year generation " + ("stopped - see the message." if failed else "done."),
                  "warn" if failed else "ok")
    period_issue = jobs.show_period_warnings(
        job, [(f"السنة {ordinals[r['idx']]}", w, (r["final"], *r.get("wk", (None, None))))
              for r in results for w in r["period_warnings"]])
    jobs.apply_period_fix(job, sections)
    if period_issue and not failed:
        job.status = ("Multi-year generation done - but a PERIOD does not match the Weekly data "
                      "(see the Period Mismatch window).", "check")
    intro = ("Generation stopped - see the red block below." if failed
             else f"{len(results)} report year(s) generated in:  {plan['folder']}")
    job.dl_result = {"title": "Multi-Year Reports", "sections": sections, "footer": footer, "intro": intro,
                     "failed": failed}
    if job.capture_queue:
        open_next_capture(job)


def open_next_capture(job: Job, after_first: bool = False):
    """tkinter _open_next_capture: opens the next year's .kmz of the screenshot queue in Google Earth."""
    ordinals = config.PREVIOUS_REPORT["ordinals"]
    if not job.capture_queue:
        if after_first and job.ge_notice is not None:
            job.ge_notice.lines.append(
                ("out", "✓ All years' screenshots are done - Step 5 can now reply with one .zip per year."))
        return
    nxt = job.capture_queue[0]
    if after_first:
        _ask(job, "show_info", "Next Year's Map",
             f"Google Earth will now open the السنة {ordinals[nxt['idx']]} map.\n\n"
             "In Google Earth's Places panel, untick (or delete) the previous year's file first, "
             "so only this year's points are visible. Then press ② again.")
    google_earth.open_in_google_earth(nxt["kmz"])
    left = len(job.capture_queue)
    job.ge_notice = Notice("info", f"Screenshot for السنة {ordinals[nxt['idx']]} ({left} left)", "", [
        ("new", f"→ Google Earth is opening {os.path.basename(nxt['kmz'])}."),
        ("detail", f"Check the map, then press ② - it is saved to "
                   f"{os.path.basename(os.path.dirname(nxt['png']))}\\{os.path.basename(nxt['png'])}")])


def download_state(job: Job) -> tuple:
    """Sidebar status of the Download step."""
    r = job.dl_result
    if r:
        return ("fail", "Multi-year stopped") if r["failed"] else ("done", f"{len(r['sections'])} year(s) made")
    if job.dl_report:
        warn = any(line.startswith("   ⚠") or line.strip().startswith("✗") for line in job.dl_report)
        return ("check", "Downloaded - check") if warn else ("done", "Downloaded")
    return "pending", "Outlook job"
