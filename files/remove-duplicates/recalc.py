"""Shared helper: recalculates a workbook with LibreOffice (own profile) and returns it with the computed values.
The recalculated copy is cached in recalculated/ and reused while the original has not changed."""
import subprocess
from pathlib import Path

import openpyxl

PROFILE = "file:///C:/Temp/lo_profile_6"


def recalculated(xlsx):
    xlsx = Path(xlsx).resolve()
    out = xlsx.parent / "recalculated"
    out.mkdir(exist_ok=True)
    target = out / xlsx.name
    if not target.exists() or target.stat().st_mtime < xlsx.stat().st_mtime:
        subprocess.run(["soffice", "-env:UserInstallation=" + PROFILE, "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                        "--outdir", str(out), str(xlsx)], check=True, capture_output=True)
    return openpyxl.load_workbook(target, data_only=True)
