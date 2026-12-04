"""LibreOffice helpers: own profile (so parallel instances do not clash) forced to the en-US locale."""
import subprocess
import tempfile
from pathlib import Path

import openpyxl

PROFILE = Path("C:/Temp/lo_profile_10")


def _profile_uri():
    user = PROFILE / "user"
    user.mkdir(parents=True, exist_ok=True)
    (user / "registrymodifications.xcu").write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
        '<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>en-US</value></prop></item>\n'
        '<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooLocale" oor:op="fuse"><value>en-US</value></prop></item>\n'
        '<item oor:path="/org.openoffice.Office.Linguistic/General"><prop oor:name="UILocale" oor:op="fuse"><value>en-US</value></prop></item>\n'
        '</oor:items>\n', encoding="utf-8")
    return PROFILE.as_uri()


def convert(xlsx, fmt, outdir):
    subprocess.run(["soffice", "-env:UserInstallation=" + _profile_uri(), "--headless", "--convert-to", fmt,
                    "--outdir", str(outdir), str(xlsx)], check=True, capture_output=True)


def recalculated(xlsx):
    """The workbook with every formula calculated by LibreOffice (values, not formulas)."""
    tmp = tempfile.mkdtemp()
    convert(xlsx, "xlsx:Calc MS Excel 2007 XML", tmp)
    return openpyxl.load_workbook(Path(tmp) / Path(xlsx).name, data_only=True)
