"""Shared helper: recalculates a workbook with LibreOffice and returns it with the computed values."""
import subprocess
import tempfile
from pathlib import Path

import openpyxl


def recalculated(xlsx):
    tmp = tempfile.mkdtemp()
    profile = Path("C:/Temp/lo_profile_4").as_uri()
    subprocess.run(["soffice", "-env:UserInstallation=" + profile, "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", tmp, str(xlsx)],
                   check=True, capture_output=True)
    return openpyxl.load_workbook(Path(tmp) / Path(xlsx).name, data_only=True)
