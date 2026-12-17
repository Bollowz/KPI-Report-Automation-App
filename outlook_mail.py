"""
Outlook (classic desktop app) helpers: find a mail folder inside the Inbox, list its emails,
and open a Reply-All with attachments for review (never sends anything by itself).
Requires pywin32 and the classic Outlook desktop app (the 'new Outlook' has no COM automation).
"""
import datetime
import html
import os
import re

OL_FOLDER_INBOX = 6
OL_MAIL_ITEM = 43
OL_FORMAT_HTML = 2


class OutlookError(Exception):
    pass


def _outlook():
    try:
        import win32com.client
    except ImportError:
        raise OutlookError("The 'pywin32' package is not installed.\nRun:  .venv\\Scripts\\python.exe -m pip install pywin32")
    try:
        return win32com.client.Dispatch("Outlook.Application")
    except Exception as e:
        raise OutlookError(f"Could not connect to Outlook (is the classic Outlook desktop app installed?)\n\n{e}")


def get_inbox_subfolder(path_parts: list):
    """Inbox -> path_parts[0] -> path_parts[1] ... (folder names compared case-insensitively)."""
    folder = _outlook().GetNamespace("MAPI").GetDefaultFolder(OL_FOLDER_INBOX)
    for part in path_parts:
        children = [f for f in folder.Folders]
        match = next((f for f in children if f.Name.strip().lower() == part.strip().lower()), None)
        if match is None:
            names = ", ".join(f.Name for f in children) or "(none)"
            raise OutlookError(f"Folder '{part}' was not found inside '{folder.Name}'.\n\nFolders there: {names}")
        folder = match
    return folder


def get_mail_folders(paths: list) -> list:
    """
    [(label, folder)] for each path under the Inbox ([] = the Inbox itself, ["KPIs"] = Inbox -> KPIs).
    A missing folder is skipped; OutlookError only if none of them is found.
    """
    found, errors = [], []
    for parts in paths:
        try:
            folder = get_inbox_subfolder(parts)
        except OutlookError as e:
            errors.append(str(e))
            continue
        found.append((folder.Name if not parts else " → ".join(parts), folder))
    if not found:
        raise OutlookError("\n\n".join(errors) or "No mail folder to read.")
    return found


_MSG_ID = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"  # PR_INTERNET_MESSAGE_ID


def _mail_key(m: dict):
    """Same email in two folders (e.g. copied by a rule into KPIs) -> same key."""
    try:
        mid = m["item"].PropertyAccessor.GetProperty(_MSG_ID)
        if mid:
            return ("id", mid)
    except Exception:
        pass
    return ("x", m["subject"].strip(), m["received"], m["sender_email"].lower())


def list_mails_in(folders: list, limit: int = 500) -> list:
    """
    Emails of several folders [(label, folder)], newest first. An email found in more than one folder is listed
    once (the copy of the first folder given) with every folder in m['folders']; m['folder'] = its own folder.
    """
    merged, seen = [], {}
    for label, folder in folders:
        for m in list_mails(folder, limit):
            key = _mail_key(m)
            if key in seen:
                if label not in seen[key]["folders"]:
                    seen[key]["folders"].append(label)
                continue
            m["folder"], m["folders"] = label, [label]
            seen[key] = m
            merged.append(m)
    merged.sort(key=lambda m: m["received"], reverse=True)
    return merged


def _to_datetime(t) -> datetime.datetime:
    return datetime.datetime(t.year, t.month, t.day, t.hour, t.minute, t.second)


def list_mails(folder, limit: int = 500) -> list:
    """Emails in the folder, newest first: [{item, subject, sender, sender_email, received}]."""
    items = folder.Items
    items.Sort("[ReceivedTime]", True)
    out, it = [], items.GetFirst()
    while it is not None and len(out) < limit:
        try:
            if it.Class == OL_MAIL_ITEM:
                out.append({
                    "item": it,
                    "subject": it.Subject or "",
                    "sender": it.SenderName or "",
                    "sender_email": getattr(it, "SenderEmailAddress", "") or "",
                    "received": _to_datetime(it.ReceivedTime),
                })
        except Exception:
            pass  # unreadable / corrupt item - skip it
        it = items.GetNext()
    return out


# Header lines Outlook writes above every quoted message (English + Arabic Outlook)
_FROM_RE = re.compile(r"^\s*(?:From|من)\s*:\s*(.*)$", re.IGNORECASE)
_SENT_RE = re.compile(r"^\s*(?:Sent|Date|تاريخ الإرسال|أرسلت|ارسلت|التاريخ)\s*:\s*(.*)$", re.IGNORECASE)


def split_thread(body: str) -> list:
    """
    Splits an email body (with its quoted replies / forwards) into separate messages:
    [{sender, sent_text, text}]. The first one is the email itself (sender / sent_text = '').
    A quoted message starts at a 'From:' line followed within 3 lines by a 'Sent:' / 'Date:' line.
    """
    lines = (body or "").replace("\r\n", "\n").split("\n")
    messages, current = [], {"sender": "", "sent_text": "", "lines": []}
    i = 0
    while i < len(lines):
        m_from = _FROM_RE.match(lines[i])
        sent = None
        if m_from:
            for j in range(i + 1, min(i + 4, len(lines))):
                m_sent = _SENT_RE.match(lines[j])
                if m_sent:
                    sent = (j, m_sent.group(1).strip())
                    break
        if m_from and sent:
            messages.append(current)
            current = {"sender": m_from.group(1).strip(), "sent_text": sent[1], "lines": []}
            i = sent[0] + 1
            # skip the rest of the header block (To:, Cc:, Subject:)
            while i < len(lines) and re.match(r"^\s*(?:To|Cc|Subject|إلى|نسخة|الموضوع)\s*:", lines[i], re.IGNORECASE):
                i += 1
            continue
        current["lines"].append(lines[i])
        i += 1
    messages.append(current)
    return [{"sender": m["sender"], "sent_text": m["sent_text"], "text": "\n".join(m["lines"]).strip()}
            for m in messages]


OL_BY_VALUE = 1  # a normal file attachment (not an embedded email / OLE object / link)
PR_ATTACHMENT_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"
_SIGNATURE_IMAGE = re.compile(r"^image\d+\.(png|jpe?g|gif|bmp|emz|wmz)$", re.IGNORECASE)


def real_attachments(mail_item) -> list:
    """The email's actual file attachments - signature / inline images are skipped."""
    out = []
    for att in mail_item.Attachments:
        try:
            if att.Type != OL_BY_VALUE:
                continue
            name = att.FileName or ""
            try:
                hidden = bool(att.PropertyAccessor.GetProperty(PR_ATTACHMENT_HIDDEN))
            except Exception:
                hidden = False  # property not set = a normal visible attachment
            if hidden or _SIGNATURE_IMAGE.match(name):
                continue
            out.append(att)
        except Exception:
            continue
    return out


PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
_RECIPIENT_TYPES = {1: "To", 2: "CC", 3: "BCC"}


def recipient_smtp(rec) -> str:
    """The recipient's real e-mail address (Exchange users have an internal '/o=...' address instead)."""
    addr = (getattr(rec, "Address", "") or "").strip()
    if "@" in addr:
        return addr
    try:
        user = rec.AddressEntry.GetExchangeUser()
        if user is not None and user.PrimarySmtpAddress:
            return user.PrimarySmtpAddress.strip()
    except Exception:
        pass
    try:
        user = rec.AddressEntry.GetExchangeDistributionList()
        if user is not None and user.PrimarySmtpAddress:
            return user.PrimarySmtpAddress.strip()
    except Exception:
        pass
    try:
        return (rec.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS) or "").strip()
    except Exception:
        return ""


def restrict_recipients(mail, allowed_domains: list):
    """
    Removes every To / CC / BCC recipient whose address is not '@<allowed domain>' (also when the address
    cannot be read - safe side). Returns (kept, removed): lists of 'To: Name <address>'.
    """
    allowed = [d.lower().lstrip("@") for d in allowed_domains]
    kept, removed = [], []
    for i in range(mail.Recipients.Count, 0, -1):  # backwards: removing shifts the indexes
        rec = mail.Recipients.Item(i)
        addr = recipient_smtp(rec)
        label = f"{_RECIPIENT_TYPES.get(rec.Type, '?')}: {rec.Name} <{addr or 'address unknown'}>"
        domain = addr.lower().rsplit("@", 1)[-1] if "@" in addr else ""
        if domain in allowed:
            kept.insert(0, label)
        else:
            mail.Recipients.Remove(i)
            removed.insert(0, label)
    return kept, removed


OL_TO, OL_CC = 1, 2


def arrange_to_cc(mail, to_addresses: list, allowed_domains=None) -> list:
    """
    Only these addresses in 'To' (added when the thread doesn't have them - if their domain is allowed);
    everyone else from 'To' moves to 'CC'. BCC is left alone. Returns notes ('added ...').
    """
    wanted = [a.strip().lower() for a in to_addresses if a and "@" in a]
    allowed = [d.lower().lstrip("@") for d in (allowed_domains or [])]
    found, notes = set(), []
    for i in range(1, mail.Recipients.Count + 1):
        rec = mail.Recipients.Item(i)
        addr = recipient_smtp(rec).lower()
        if addr in wanted:
            rec.Type = OL_TO
            found.add(addr)
        elif rec.Type == OL_TO:
            rec.Type = OL_CC
    for addr in wanted:
        if addr in found:
            continue
        if allowed and addr.rsplit("@", 1)[-1] not in allowed:
            notes.append(f"{addr} was not added to 'To' - not an allowed domain")
            continue
        rec = mail.Recipients.Add(addr)
        rec.Type = OL_TO
        notes.append(f"{addr} was not in the thread - added to 'To'")
    try:
        mail.Recipients.ResolveAll()
    except Exception:
        pass
    return notes


def open_reply_all(mail_item, attachments: list, body_text: str, allowed_domains=None, to_only=None) -> dict:
    """
    Opens a Reply-All window with the files attached and the text above the quoted email (and signature).
    allowed_domains: recipients outside these domains are removed BEFORE the window opens.
    to_only: these addresses are the only 'To' recipients; everyone else (still allowed) goes to 'CC'.
    Returns {reply, kept, removed, notes}.
    """
    reply = mail_item.ReplyAll()
    kept, removed = restrict_recipients(reply, allowed_domains) if allowed_domains else ([], [])
    notes = arrange_to_cc(reply, to_only, allowed_domains) if to_only else []
    if to_only and allowed_domains:  # the new 'To' list: nothing outside the domains
        kept, removed_late = restrict_recipients(reply, allowed_domains)
        removed += removed_late
    for path in attachments:
        reply.Attachments.Add(os.path.abspath(path))
    reply.Display(False)  # shows the window and inserts the user's signature
    if body_text:
        if reply.BodyFormat == OL_FORMAT_HTML:
            lines = "<br>".join(html.escape(line) for line in body_text.splitlines())
            block = f'<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt">{lines}<br><br></div>'
            body = reply.HTMLBody
            m = re.search(r"<body[^>]*>", body, re.IGNORECASE)
            reply.HTMLBody = body[:m.end()] + block + body[m.end():] if m else block + body
        else:
            reply.Body = body_text + "\r\n\r\n" + reply.Body
    if allowed_domains:  # check again after the window opened (nothing may have been added meanwhile)
        kept, removed_late = restrict_recipients(reply, allowed_domains)
        removed += removed_late
    try:
        reply.GetInspector.Activate()  # bring the reply window to the front
    except Exception:
        pass
    return {"reply": reply, "kept": kept, "removed": removed, "notes": notes}
