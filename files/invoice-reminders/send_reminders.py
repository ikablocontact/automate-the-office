"""Sends overdue-invoice reminders from invoices.xlsx.
Safe by default: without --send it only prints a plan. It only talks to the local test mail server."""
import argparse
import re
import smtplib
import sys
from datetime import date, datetime
from email.message import EmailMessage

import openpyxl

TODAY = date(2026, 11, 17)            # fixed on purpose
SMTP_HOST, SMTP_PORT = "127.0.0.1", 8025
SENDER = "accounts@demo-shop.example"
STAGES = [(30, 3, "Final notice"), (7, 2, "Second reminder"), (1, 1, "Friendly reminder")]
EMAIL_OK = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def stage_for(days_overdue):
    for min_days, stage, name in STAGES:
        if days_overdue >= min_days:
            return stage, name
    return 0, ""


def read_invoices(path, today):
    ws = openpyxl.load_workbook(path)["Invoices"]
    for row in range(2, ws.max_row + 1):
        inv, client, email, amount, due, paid, last = (ws.cell(row, c).value for c in range(1, 8))
        if isinstance(due, datetime):
            due = due.date()
        days = 0 if paid else max(0, (today - due).days)
        stage, name = stage_for(days)
        if stage == 0:
            status = "none"
        elif not EMAIL_OK.match(email or ""):
            status = "bad email"
        elif stage <= (last or 0):
            status = "already sent"
        else:
            status = "send"
        yield dict(row=row, inv=inv, client=client, email=email, amount=amount, due=due,
                   days=days, stage=stage, name=name, status=status)


def days_text(n):
    return f"{n} day" + ("" if n == 1 else "s")


def build_message(r):
    msg = EmailMessage()
    msg["From"], msg["To"] = SENDER, r["email"]
    msg["Subject"] = f"{r['name']}: invoice {r['inv']} is {days_text(r['days'])} overdue"
    msg.set_content(
        f"Hello {r['client']},\n\n"
        f"Invoice {r['inv']} for {r['amount']:,.2f} EUR was due on {r['due']:%d %b %Y}.\n"
        f"It is now {days_text(r['days'])} overdue.\n\n"
        "If you have already paid, please ignore this message.\n\n"
        "Thank you,\nAccounts team (demo data)\n")
    return msg


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--send", action="store_true", help="really send (to the local test server)")
    ap.add_argument("--today", type=date.fromisoformat, default=TODAY)
    ap.add_argument("--file", default="invoices.xlsx")
    a = ap.parse_args()

    rows = list(read_invoices(a.file, a.today))
    print(f"Report date: {a.today}")
    for r in rows:
        if r["status"] != "none":
            print(f"{r['inv']}  {r['client']:<19} {days_text(r['days']):>7}  stage {r['stage']}  {r['status']}")
    todo = [r for r in rows if r["status"] == "send"]
    count = lambda s: sum(1 for r in rows if r["status"] == s)
    print(f"To send: {len(todo)} | bad email: {count('bad email')} | "
          f"already sent: {count('already sent')} | not due or paid: {count('none')}")
    if not a.send or not todo:
        print("Dry run: nothing sent." if not a.send else "Nothing to send.")
        return 0

    wb = openpyxl.load_workbook(a.file)
    ws = wb["Invoices"]
    sent = 0
    try:
        with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=5) as smtp:
            for r in todo:
                smtp.send_message(build_message(r))
                ws.cell(r["row"], 7).value = r["stage"]       # only after the server accepted it
                ws.cell(r["row"], 8).value = a.today
                sent += 1
    except OSError as e:
        print(f"Could not send: {type(e).__name__}. {sent} sent; the rest stay unmarked.")
        wb.save(a.file)
        return 1
    wb.save(a.file)
    print(f"Sent {sent} emails and updated the sheet.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
