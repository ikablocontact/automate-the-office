"""Runs the whole case from a clean start and captures every output into salidas/ (the video shows these files)."""
import shutil
import socket
import subprocess
import sys
import time
from pathlib import Path

OUT = Path("salidas")
OUT.mkdir(exist_ok=True)


def run(cmd, outfile):
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
    text = (r.stdout + r.stderr).rstrip("\n") + "\n"
    (OUT / outfile).write_text(text, encoding="utf-8")
    print(f"$ {' '.join(cmd)}  -> {outfile} (exit {r.returncode})")
    print(text)
    return r.returncode


shutil.rmtree("inbox", ignore_errors=True)
shutil.copy("invoices_start.xlsx", "invoices.xlsx")

# dry run first, and a real run with no server listening (nothing must be marked as sent)
run([sys.executable, "send_reminders.py"], "plan.txt")
run([sys.executable, "send_reminders.py", "--send"], "sin_servidor.txt")
assert Path("inbox").exists() is False
import openpyxl
_g = lambda f: [c.value for c in openpyxl.load_workbook(f)["Invoices"]["G"]]
assert _g("invoices.xlsx") == _g("invoices_start.xlsx"), "sheet changed although nothing was sent"

log = open(OUT / "servidor.txt", "w", encoding="utf-8")
server = subprocess.Popen([sys.executable, "-u", "test_mail_server.py"], stdout=log, stderr=subprocess.STDOUT)
for _ in range(50):
    try:
        socket.create_connection(("127.0.0.1", 8025), timeout=0.2).close()
        break
    except OSError:
        time.sleep(0.2)
try:
    run([sys.executable, "send_reminders.py", "--send"], "envio.txt")
    run([sys.executable, "send_reminders.py", "--send"], "segunda.txt")
    time.sleep(0.5)
finally:
    server.terminate()
    server.wait()
    log.close()
run([sys.executable, "show_inbox.py", "INV-2009"], "mensaje.txt")
run([sys.executable, "verify.py"], "verificacion.txt")
shutil.copy("invoices.xlsx", "invoices_after.xlsx")
