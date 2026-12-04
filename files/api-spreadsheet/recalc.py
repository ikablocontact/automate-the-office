"""Shared helper: recalculates a workbook with LibreOffice (own profile) and returns it with the computed values."""
import subprocess
import tempfile
from pathlib import Path

import openpyxl

PROFILE = "file:///C:/Temp/lo_profile_8"


def recalculated(xlsx):
    tmp = tempfile.mkdtemp()
    subprocess.run(["soffice", "-env:UserInstallation=" + PROFILE, "--headless", "--convert-to",
                    "xlsx:Calc MS Excel 2007 XML", "--outdir", tmp, str(xlsx)], check=True, capture_output=True)
    return openpyxl.load_workbook(Path(tmp) / Path(xlsx).name, data_only=True)
