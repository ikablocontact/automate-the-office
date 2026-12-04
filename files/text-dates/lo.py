"""LibreOffice helpers for this case. Uses OWN profiles (one per locale) so it never clashes with other LibreOffice runs.
The locale matters here: LibreOffice reads date text according to it, which is exactly the point of the video."""
import subprocess
import tempfile
from pathlib import Path

import openpyxl

PROFILE_ROOT = Path("C:/Temp")


def _profile(locale):
    """Profile folder whose language/locale settings are `locale` (e.g. en-US or es-ES). The interface stays en-US."""
    root = PROFILE_ROOT / ("lo_profile_9_" + locale)
    user = root / "user"
    user.mkdir(parents=True, exist_ok=True)
    (user / "registrymodifications.xcu").write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
        f'<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>{locale}</value></prop></item>\n'
        f'<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooLocale" oor:op="fuse"><value>{locale}</value></prop></item>\n'
        '<item oor:path="/org.openoffice.Office.Linguistic/General"><prop oor:name="UILocale" oor:op="fuse"><value>en-US</value></prop></item>\n'
        '</oor:items>\n', encoding="utf-8")
    return root


def convert(xlsx, target, locale="en-US", outdir=None):
    """Runs soffice --convert-to <target> and returns the output path."""
    outdir = Path(outdir or tempfile.mkdtemp())
    subprocess.run(["soffice", "-env:UserInstallation=" + _profile(locale).as_uri(), "--headless", "--convert-to", target,
                    "--outdir", str(outdir), str(Path(xlsx).resolve())], check=True, capture_output=True)
    ext = target.split(":")[0]
    return outdir / (Path(xlsx).stem + "." + ext)


def recalculated(xlsx, locale="en-US"):
    """Opens the workbook in LibreOffice (with the given locale), recalculates, and returns it with the computed values."""
    return openpyxl.load_workbook(convert(xlsx, "xlsx:Calc MS Excel 2007 XML", locale), data_only=True)
