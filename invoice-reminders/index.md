# Send Email From Excel Automatically: Overdue Invoice Reminders (Python)

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/trqlscxP1tc" title="Send Email From Excel Automatically: Overdue Invoice Reminders (Python)" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

How do you send email from an Excel invoice list automatically? We build a small invoice tracker with 16 fictional invoices, a Python script that sends a friendly reminder, a second reminder or a final notice depending on the days overdue, and a local test mail server that catches every message, so no real email is ever sent. We test the date rules at the exact boundaries (1, 7 and 30 days), see that a second run sends nothing twice, what happens when the mail server is down, and check the result with an independent script. The sheet was recalculated in LibreOffice, not in desktop Excel. Sending real email needs your own mail account and is not covered.

Watch the video on YouTube: [https://youtu.be/trqlscxP1tc](https://youtu.be/trqlscxP1tc). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 The problem](https://youtu.be/trqlscxP1tc?t=0)
- [0:15 The sheet and the rules](https://youtu.be/trqlscxP1tc?t=15)
- [1:02 Dry run](https://youtu.be/trqlscxP1tc?t=62)
- [1:21 A safe test server](https://youtu.be/trqlscxP1tc?t=81)
- [1:45 Sending the emails](https://youtu.be/trqlscxP1tc?t=105)
- [2:37 Safety checks](https://youtu.be/trqlscxP1tc?t=157)
- [3:20 Checking the result](https://youtu.be/trqlscxP1tc?t=200)
- [3:40 Limits](https://youtu.be/trqlscxP1tc?t=220)
- [4:08 Next video](https://youtu.be/trqlscxP1tc?t=248)

## The problem

Late invoices often stay late because nobody remembers to chase them. In this video we build a sheet and a script that send the right reminder to the right client. And we test it without sending a single real email.

## The sheet and the rules

Here are 16 invoices from a fictional company. Formulas work out the days overdue from the due date, then the reminder stage, then the action. The report date is fixed at 17 November 2026, so you will see exactly what we see. A real sheet would use TODAY. Green means send, red is a bad email address, and yellow means already sent.

*On screen: invoices.xlsx · Invoices, see it at [0:15](https://youtu.be/trqlscxP1tc?t=15).*

Now the rules, in Python. The script has its own fixed date, the same 17 November 2026. A friendly reminder starts at 1 day overdue. A second reminder starts at 7 days. A final notice starts at 30 days. An invoice due today is not overdue yet, and a paid invoice never gets anything.

`send_reminders.py`, lines 12 to 23:

```python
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
```

## Dry run

First run, without the send option. This only prints a plan. 9 reminders are ready. One invoice has a bad email address, so it is reported and not skipped in silence. One reminder was already sent. And 5 invoices are not due or already paid.

```console
$ python send_reminders.py
Report date: 2026-11-17
INV-2001  Bluebird Bakery     43 days  stage 3  send
INV-2002  Harbor Print Shop   18 days  stage 2  send
INV-2003  Pine & Oak Studio    5 days  stage 1  send
INV-2007  Maple Street Books   7 days  stage 2  send
INV-2008  Sunrise Yoga          1 day  stage 1  send
INV-2009  Delta Tile Works    30 days  stage 3  send
INV-2010  Orchard Cafe        16 days  stage 2  bad email
INV-2011  Nova Dental         14 days  stage 2  already sent
INV-2012  Riverbend Tours      3 days  stage 1  send
INV-2013  Kite & Co           50 days  stage 3  send
INV-2016  Ferris Hardware     12 days  stage 2  send
To send: 9 | bad email: 1 | already sent: 1 | not due or paid: 5
Dry run: nothing sent.
```

## A safe test server

To test safely, we write a tiny mail server. It listens only on this computer, at address 127.0.0.1, and saves every message as a file in an inbox folder. Nothing leaves this PC and no real mailbox is involved. Even the addresses end in dot example, a name reserved for examples.

`test_mail_server.py`, lines 9 to 29:

```python
HOST, PORT = "127.0.0.1", 8025
INBOX = Path("inbox")


class SaveToInbox:
    count = 0

    async def handle_DATA(self, server, session, envelope):
        SaveToInbox.count += 1
        n, to = SaveToInbox.count, envelope.rcpt_tos[0]
        msg = message_from_bytes(envelope.content)
        INBOX.mkdir(exist_ok=True)
        (INBOX / f"{n:02d}_{to}.eml").write_bytes(envelope.content)
        print(f"{n:02d}  {to:<30} {msg['Subject']}", flush=True)
        return "250 Message saved to the inbox folder"


if __name__ == "__main__":
    controller = Controller(SaveToInbox(), hostname=HOST, port=PORT)
    controller.start()
    print(f"Test mail server on {HOST}:{PORT} (this PC only, nothing leaves it)", flush=True)
```

## Sending the emails

Now the real run, with the send option. The script sends 9 emails, one by one. And it writes the stage into the sheet only after the server has accepted each one.

```console
$ python send_reminders.py --send
Report date: 2026-11-17
INV-2001  Bluebird Bakery     43 days  stage 3  send
INV-2002  Harbor Print Shop   18 days  stage 2  send
INV-2003  Pine & Oak Studio    5 days  stage 1  send
INV-2007  Maple Street Books   7 days  stage 2  send
INV-2008  Sunrise Yoga          1 day  stage 1  send
INV-2009  Delta Tile Works    30 days  stage 3  send
INV-2010  Orchard Cafe        16 days  stage 2  bad email
INV-2011  Nova Dental         14 days  stage 2  already sent
INV-2012  Riverbend Tours      3 days  stage 1  send
INV-2013  Kite & Co           50 days  stage 3  send
INV-2016  Ferris Hardware     12 days  stage 2  send
To send: 9 | bad email: 1 | already sent: 1 | not due or paid: 5
Sent 9 emails and updated the sheet.
```

On the other side, the test server received them. Nine messages, with the right stage for each client: three final notices, three second reminders and three friendly ones.

```console
$ python test_mail_server.py
Test mail server on 127.0.0.1:8025 (this PC only, nothing leaves it)
01  billing@bluebird.example       Final notice: invoice INV-2001 is 43 days overdue
02  accounts@harborprint.example   Second reminder: invoice INV-2002 is 18 days overdue
03  office@pineoak.example         Friendly reminder: invoice INV-2003 is 5 days overdue
04  shop@maplebooks.example        Second reminder: invoice INV-2007 is 7 days overdue
05  team@sunriseyoga.example       Friendly reminder: invoice INV-2008 is 1 day overdue
06  accounts@deltatile.example     Final notice: invoice INV-2009 is 30 days overdue
07  bookings@riverbend.example     Friendly reminder: invoice INV-2012 is 3 days overdue
08  finance@kiteco.example         Final notice: invoice INV-2013 is 50 days overdue
09  accounts@ferris.example        Second reminder: invoice INV-2016 is 12 days overdue
```

This is one saved message. It is for the invoice that is exactly 30 days overdue. Day 30 is the boundary, so it gets the final notice, as the rules say. The words are simple, and there is a line for people who already paid.

```console
$ python show_inbox.py INV-2009
From:    accounts@demo-shop.example
To:      accounts@deltatile.example
Subject: Final notice: invoice INV-2009 is 30 days overdue

Hello Delta Tile Works,

Invoice INV-2009 for 3,420.00 EUR was due on 18 Oct 2026.
It is now 30 days overdue.

If you have already paid, please ignore this message.

Thank you,
Accounts team (demo data)
```

Back in the sheet, the last stage sent and its date are now filled in for 9 invoices. The action column now says already sent.

*On screen: invoices.xlsx · Invoices, see it at [2:27](https://youtu.be/trqlscxP1tc?t=147).*

## Safety checks

Now the most important test: run the same command again. It finds 0 to send, because every stage is already in the sheet. Nobody gets the same email twice. The bad address is still reported, every time, until someone fixes it.

```console
$ python send_reminders.py --send
Report date: 2026-11-17
INV-2001  Bluebird Bakery     43 days  stage 3  already sent
INV-2002  Harbor Print Shop   18 days  stage 2  already sent
INV-2003  Pine & Oak Studio    5 days  stage 1  already sent
INV-2007  Maple Street Books   7 days  stage 2  already sent
INV-2008  Sunrise Yoga          1 day  stage 1  already sent
INV-2009  Delta Tile Works    30 days  stage 3  already sent
INV-2010  Orchard Cafe        16 days  stage 2  bad email
INV-2011  Nova Dental         14 days  stage 2  already sent
INV-2012  Riverbend Tours      3 days  stage 1  already sent
INV-2013  Kite & Co           50 days  stage 3  already sent
INV-2016  Ferris Hardware     12 days  stage 2  already sent
To send: 0 | bad email: 1 | already sent: 10 | not due or paid: 5
Nothing to send.
```

One more risk: the mail server is down. Then the script must not pretend. It marks an invoice as sent only after the server accepts the message, and it catches the connection error.

`send_reminders.py`, lines 83 to 98:

```python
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
```

We switched the server off and ran it again from a clean start. The script says it could not send, and 0 sent. The sheet does not change, so the next run will try again.

```console
$ python send_reminders.py --send
Report date: 2026-11-17
INV-2001  Bluebird Bakery     43 days  stage 3  send
INV-2002  Harbor Print Shop   18 days  stage 2  send
INV-2003  Pine & Oak Studio    5 days  stage 1  send
INV-2007  Maple Street Books   7 days  stage 2  send
INV-2008  Sunrise Yoga          1 day  stage 1  send
INV-2009  Delta Tile Works    30 days  stage 3  send
INV-2010  Orchard Cafe        16 days  stage 2  bad email
INV-2011  Nova Dental         14 days  stage 2  already sent
INV-2012  Riverbend Tours      3 days  stage 1  send
INV-2013  Kite & Co           50 days  stage 3  send
INV-2016  Ferris Hardware     12 days  stage 2  send
To send: 9 | bad email: 1 | already sent: 1 | not due or paid: 5
Could not send: ConnectionRefusedError. 0 sent; the rest stay unmarked.
```

## Checking the result

As always, we check the check. A separate script, which does not use the sending code, recomputes everything from the raw dates. The sheet's own formulas agree on 16 of 16 rows. And the 9 emails received match the 9 expected: none missing, none extra, none twice.

```console
$ python verify.py
Invoices checked:              16
Sheet formulas agree:          16 of 16
Emails expected:               9
Emails received:               9
Matching (to, invoice, stage): 9
Days overdue correct in text:  9
Stage 1 / 2 / 3 emails: 3 / 3 / 3
Missing: 0 | unexpected: 0 | duplicates: 0
Rows marked in the sheet:      9
RESULT: MATCH
```

## Limits

Be honest about the limits. We only tested with a local test server, and no real mail account was used. Sending real email needs your own account and its settings, and this video does not cover that. The sheet was recalculated in LibreOffice, not in desktop Excel. The script counts calendar days, with no weekends or holidays. And the rules and wording for payment reminders differ by country, and we did not check them.

**What this does not cover**

- Local test server only: no real mail account was used
- Real sending needs your own account and settings: not covered
- Sheet recalculated in LibreOffice, not in desktop Excel
- Calendar days only: no weekends or holidays
- Reminder rules and wording differ by country: not checked

## Next video

Next time, an Excel expense tracker. We turn a messy sheet into a clean one.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/invoice-reminders/`](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/).

- [build_case.py](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/build_case.py)
- [invoices.xlsx](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/invoices.xlsx)
- [invoices_after.xlsx](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/invoices_after.xlsx)
- [invoices_start.xlsx](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/invoices_start.xlsx)
- [recalc.py](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/recalc.py)
- [run_case.py](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/run_case.py)
- [send_reminders.py](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/send_reminders.py)
- [show_inbox.py](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/show_inbox.py)
- [test_mail_server.py](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/test_mail_server.py)
- [verify.py](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/verify.py)
- [outputs/envio.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/outputs/envio.txt)
- [outputs/mensaje.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/outputs/mensaje.txt)
- [outputs/plan.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/outputs/plan.txt)
- [outputs/segunda.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/outputs/segunda.txt)
- [outputs/servidor.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/outputs/servidor.txt)
- [outputs/sin_servidor.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/outputs/sin_servidor.txt)
- [outputs/verificacion.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-reminders/outputs/verificacion.txt)

## More

- Video: [Send Email From Excel Automatically: Overdue Invoice Reminders (Python)](https://youtu.be/trqlscxP1tc)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
