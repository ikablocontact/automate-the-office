"""Runs the whole case and captures every output in salidas/ (the video quotes only these files).
Needs soffice and ffmpeg-free; run it from this folder: python run_case.py"""
import os
import shutil
import subprocess
import sys
from pathlib import Path

here = Path(__file__).parent.resolve()
os.chdir(here)
salidas = here / "salidas"
salidas.mkdir(exist_ok=True)
env = dict(os.environ, PYTHONIOENCODING="utf-8")


def run(args, cwd=here, save=None):
    res = subprocess.run([sys.executable] + args, cwd=cwd, capture_output=True, text=True, encoding="utf-8", env=env)
    text = res.stdout + res.stderr
    print(">>", " ".join(args), "->", res.returncode)
    print(text)
    if save:
        (salidas / save).write_text(text, encoding="utf-8")
    if res.returncode != 0:
        sys.exit("FAILED: " + " ".join(args))


run(["make_data.py"])
run(["build_dashboard.py", "exports"], save="carga.txt")
run(["render_sheet.py"])
run(["verify.py", "exports"], save="verificacion.txt")
run(["naive_check.py", "exports"], save="sin_limpiar.txt")

# next Monday: the new file lands in the folder and the same command is run again
work = here / "_w42"
if work.exists():
    shutil.rmtree(work)
shutil.copytree(here / "exports", work / "exports")
shutil.copy(here / "next_week" / "orders_2026-W42.csv", work / "exports")
run([str(here / "build_dashboard.py"), "exports"], cwd=work, save="lunes.txt")
shutil.copy(work / "kpi_dashboard.xlsx", here / "kpi_dashboard_w42.xlsx")
run(["render_sheet.py", "kpi_dashboard_w42.xlsx", "_w42"])
run(["verify.py", "_w42/exports", "kpi_dashboard_w42.xlsx"], save="verificacion_w42.txt")
shutil.rmtree(work)
