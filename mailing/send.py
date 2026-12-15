"""Mailing automation: send personalised emails from a Google Sheet via SMTP.

- Contacts and statuses live in the first tab of a Google Sheet. Required columns:
  "email" and "sent". The script adds "sender", "sent_at" and "error" if missing.
  Any other column can be used as a {{placeholder}} in the templates.
- Every email goes to exactly one recipient (the "To" field).
- Attachments: every file in mailing/attachments/.
- An Excel report is written to mailing/reports/ after every run.

Usage:
    python send.py --dry-run           # sends and writes nothing
    python send.py --test you@x.com    # one real test email to this address
    python send.py                     # real run, up to the daily limit

Secrets (environment variables): MAIL_PASSWORD, GOOGLE_SERVICE_ACCOUNT_JSON.
Optional overrides of config.ini: SHEET_ID, SMTP_HOST, SMTP_PORT, MAIL_LOGIN, MAIL_SENDER_NAME.
"""
import argparse
import configparser
import json
import mimetypes
import os
import random
import re
import smtplib
import ssl
import sys
import time
from datetime import datetime
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
TZ = ZoneInfo(os.environ.get("MAILING_TZ", "Europe/Berlin"))
EMAIL_RE = re.compile(r"^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$")
PLACEHOLDER = "TODO_CONTENT"
COL_EMAIL, COL_SENT, COL_SENDER = "email", "sent", "sender"
COL_DATE, COL_ERROR = "sent_at", "error"


def render(text, row):
    """Replace {{column}} with the value from the sheet row."""
    return re.sub(r"\{\{\s*(.+?)\s*\}\}", lambda m: str(row.get(m.group(1).lower(), "") or ""), text)


def plan_queue(values, limit, today):
    """Pick the rows to send from the raw sheet values.

    Returns (queue, headers, sent_today). queue is a list of (row_number, dict).
    Skips handled rows and duplicate addresses, and subtracts mails already sent today.
    """
    headers = [h.strip().lower() for h in values[0]]
    if COL_EMAIL not in headers or COL_SENT not in headers:
        raise SystemExit(f'The sheet needs the columns "{COL_EMAIL}" and "{COL_SENT}".')
    i_mail, i_sent = headers.index(COL_EMAIL), headers.index(COL_SENT)
    i_date = headers.index(COL_DATE) if COL_DATE in headers else None

    def cell(r, i):
        return r[i].strip() if i is not None and i < len(r) else ""

    def pending(r):  # not sent yet: empty cell or "no"
        return cell(r, i_sent).lower() in ("", "no")

    handled, sent_today = set(), 0
    for r in values[1:]:
        if not pending(r):
            handled.add(cell(r, i_mail).lower())
            if cell(r, i_sent).lower() == "yes" and cell(r, i_date).startswith(today):
                sent_today += 1
    remaining = max(0, limit - sent_today)

    queue, seen = [], set()
    for n, r in enumerate(values[1:], start=2):
        mail = cell(r, i_mail)
        if not mail or not pending(r):
            continue
        key = mail.lower()
        if key in handled or key in seen:  # already contacted, or listed twice
            continue
        seen.add(key)
        row = {h: cell(r, i) for i, h in enumerate(headers) if h}
        queue.append((n, row))
        if len(queue) >= remaining:
            break
    return queue, headers, sent_today


def load_attachments():
    folder = BASE / "attachments"
    return sorted(p for p in folder.iterdir() if p.is_file() and p.name != ".gitkeep") if folder.exists() else []


def build_message(login, sender_name, recipient, row, subject_tpl, html_tpl, text_tpl, attachments, unsub):
    """Plain one-to-one email (recipient in the To field)."""
    msg = EmailMessage()
    msg["From"] = f"{sender_name} <{login}>"
    msg["To"] = recipient
    msg["Subject"] = render(subject_tpl, row)
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=login.split("@")[1])
    if unsub:
        msg["List-Unsubscribe"] = f"<mailto:{unsub}?subject=unsubscribe>"
    msg.set_content(render(text_tpl, row))
    msg.add_alternative(render(html_tpl, row), subtype="html")
    for p in attachments:
        ctype = mimetypes.guess_type(p.name)[0] or "application/octet-stream"
        main, sub = ctype.split("/", 1)
        msg.add_attachment(p.read_bytes(), maintype=main, subtype=sub, filename=p.name)
    return msg


def write_report(results, started, finished, out_dir):
    out_dir.mkdir(exist_ok=True)
    path = out_dir / f"report_{started:%Y-%m-%d_%H%M}.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    for line in [
        ("Start", f"{started:%Y-%m-%d %H:%M:%S}"),
        ("End", f"{finished:%Y-%m-%d %H:%M:%S}"),
        ("Sent", sum(r["status"] == "SENT" for r in results)),
        ("Errors", sum(r["status"] == "ERROR" for r in results)),
        ("Skipped (invalid address)", sum(r["status"] == "SKIPPED" for r in results)),
        ("Processed in total", len(results)),
    ]:
        ws.append(line)
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 22
    for r in ws.iter_rows(min_col=1, max_col=1):
        r[0].font = Font(bold=True)

    det = wb.create_sheet("Details")
    det.append(["Email", "Status", "Time", "Error"])
    for c in det[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="305496")
    colors = {"SENT": "C6EFCE", "ERROR": "FFC7CE", "SKIPPED": "FFEB9C"}
    for r in results:
        det.append([r["email"], r["status"], r["time"], r["error"]])
        det.cell(row=det.max_row, column=2).fill = PatternFill("solid", fgColor=colors[r["status"]])
    for i, w in enumerate([40, 14, 12, 60], 1):
        det.column_dimensions[get_column_letter(i)].width = w
    wb.save(path)
    return path


def open_sheet(sheet_id):
    import gspread
    from google.oauth2.service_account import Credentials

    raw = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON")
    if not raw:
        sys.exit("GOOGLE_SERVICE_ACCOUNT_JSON is missing (Google service account key).")
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    creds = Credentials.from_service_account_info(json.loads(raw), scopes=scopes)
    return gspread.authorize(creds).open_by_key(sheet_id).get_worksheet(0)  # first tab


def ensure_columns(ws, headers):
    """Append the missing sender / sent_at / error columns to the header row."""
    from gspread.utils import rowcol_to_a1

    for name in (COL_SENDER, COL_DATE, COL_ERROR):
        if name not in headers:
            headers.append(name)
            col = len(headers)
            if col > ws.col_count:
                ws.add_cols(col - ws.col_count)
            ws.update(range_name=rowcol_to_a1(1, col), values=[[name]])
    return headers


def smtp_connect(host, port, login, password):
    server = smtplib.SMTP_SSL(host, port, context=ssl.create_default_context(), timeout=60)
    server.login(login, password)
    return server


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true", help="send and write nothing")
    ap.add_argument("--test", metavar="ADDRESS", help="send one real test email to this address")
    args = ap.parse_args()

    cp = configparser.ConfigParser()
    cp.read(BASE / "config.ini", encoding="utf-8")
    cfg = dict(cp["mail"])
    sheet_id = os.environ.get("SHEET_ID") or cfg["sheet_id"]
    host = os.environ.get("SMTP_HOST") or cfg["smtp_host"]
    port = int(os.environ.get("SMTP_PORT") or cfg.get("smtp_port", 465))
    login = os.environ.get("MAIL_LOGIN") or cfg["login"]
    sender_name = os.environ.get("MAIL_SENDER_NAME") or cfg["sender_name"]
    unsub = cfg.get("unsubscribe_mail") or login
    limit = int(cfg.get("daily_limit", 50))
    pmin, pmax = int(cfg.get("pause_min_s", 20)), int(cfg.get("pause_max_s", 40))
    password = os.environ.get("MAIL_PASSWORD")

    subject_tpl = (BASE / "subject.txt").read_text(encoding="utf-8").strip()
    html_tpl = (BASE / "template.html").read_text(encoding="utf-8")
    text_tpl = (BASE / "template.txt").read_text(encoding="utf-8")
    attachments = load_attachments()
    live = not args.dry_run

    if live and any(PLACEHOLDER in t for t in (subject_tpl, html_tpl, text_tpl)):
        print(f"::warning::The templates still contain {PLACEHOLDER}. Fill in subject.txt, "
              "template.html and template.txt. Nothing was sent.")
        return
    if live and (not password or login.startswith("you@")):
        sys.exit("Set the login in config.ini (or MAIL_LOGIN) and the MAIL_PASSWORD secret.")

    today = datetime.now(TZ).strftime("%Y-%m-%d")
    ws = idx = None
    if args.test:
        if not EMAIL_RE.match(args.test):
            sys.exit("Invalid test address.")
        queue, sent_today = [(None, {"email": args.test, "first_name": "Test", "company": "Test Co"})], 0
    else:
        ws = open_sheet(sheet_id)
        values = ws.get_all_values()
        queue, headers, sent_today = plan_queue(values, limit, today)
        if live:
            headers = ensure_columns(ws, headers)
        idx = {h: i + 1 for i, h in enumerate(headers) if h}

    print(f"Already sent today: {sent_today}, to send now: {len(queue)} (daily limit {limit}), "
          f"attachments: {len(attachments)}")
    started = datetime.now(TZ)
    results, server = [], None
    try:
        if live and queue:
            server = smtp_connect(host, port, login, password)
        for n, (r, row) in enumerate(queue, 1):
            email = row["email"].strip()
            now = datetime.now(TZ)
            res = {"email": email, "status": "", "time": f"{now:%H:%M:%S}", "error": ""}
            if not EMAIL_RE.match(email):
                res.update(status="SKIPPED", error="Invalid email address")
            elif not live:
                res.update(status="SENT", error="(dry run, nothing was sent)")
            else:
                msg = build_message(login, sender_name, email, row, subject_tpl, html_tpl, text_tpl, attachments, unsub)
                try:
                    try:
                        server.send_message(msg)
                    except smtplib.SMTPServerDisconnected:  # connection dropped: reconnect once
                        server = smtp_connect(host, port, login, password)
                        server.send_message(msg)
                    res["status"] = "SENT"
                except Exception as e:
                    res.update(status="ERROR", error=str(e)[:300])
            results.append(res)
            print(f"[{n}/{len(queue)}] {email}: {res['status']} {res['error']}")

            if r and live:  # write the status to the sheet right after each email
                from gspread.utils import rowcol_to_a1

                ok = res["status"] == "SENT"
                cells = {
                    COL_SENT: "yes" if ok else "error",  # "error" stops endless retries; clear the cell to retry
                    COL_SENDER: login if ok else "",
                    COL_DATE: f"{now:%Y-%m-%d %H:%M:%S}",
                    COL_ERROR: res["error"],
                }
                ws.batch_update([{"range": rowcol_to_a1(r, idx[k]), "values": [[v]]} for k, v in cells.items() if k in idx])
            if live and n < len(queue):
                time.sleep(random.uniform(pmin, pmax))
    finally:
        if server:
            try:
                server.quit()
            except Exception:
                pass

    report = write_report(results, started, datetime.now(TZ), BASE / "reports")
    print(f"Report: {report}")
    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary:
        ok = sum(r["status"] == "SENT" for r in results)
        err = sum(r["status"] == "ERROR" for r in results)
        with open(summary, "a", encoding="utf-8") as f:
            f.write(f"### Mailing {today}\n\nSent: **{ok}**, errors: **{err}**, "
                    f"skipped: **{len(results) - ok - err}**\n")


if __name__ == "__main__":
    main()
