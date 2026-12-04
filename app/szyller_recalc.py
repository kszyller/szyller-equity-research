"""Recalculate a workbook so its formula results are stored in the file.
Order: Microsoft Excel (Windows, via COM) -> LibreOffice (if installed). Raises if neither is available."""
import os
import shutil
import subprocess
import sys
from pathlib import Path


def _excel(path: Path):
    import pythoncom  # noqa: F401  (part of pywin32)
    import win32com.client as win32
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(str(path.resolve()))
        xl.CalculateFull()
        wb.Save()
        wb.Close(SaveChanges=False)
    finally:
        xl.Quit()


def _soffice_path():
    cands = [shutil.which("soffice"), shutil.which("libreoffice"),
             r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"]
    return next((c for c in cands if c and os.path.exists(c)), None)


def _libreoffice(path: Path, soffice: str):
    out = path.parent / "_recalc"
    out.mkdir(exist_ok=True)
    prof = os.environ.get("SZYLLER_LO_PROFILE")  # separate profile per process lets several recalculations run at once
    extra = [f"-env:UserInstallation=file://{prof}"] if prof else []
    subprocess.run([soffice, *extra, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(out), str(path)],
                   check=True, capture_output=True, timeout=180)
    shutil.move(str(out / path.name), str(path))
    shutil.rmtree(out, ignore_errors=True)


def recalc(path, log=None):
    path = Path(path)
    errors = []
    if sys.platform == "win32":
        try:
            _excel(path)
            if log: log.info("Recalculated with Microsoft Excel")
            return "excel"
        except Exception as e:
            errors.append(f"Excel: {e}")
    soffice = _soffice_path()
    if soffice:
        try:
            _libreoffice(path, soffice)
            if log: log.info("Recalculated with LibreOffice")
            return "libreoffice"
        except Exception as e:
            errors.append(f"LibreOffice: {e}")
    raise RuntimeError("Could not recalculate the model. Install Microsoft Excel (desktop) or LibreOffice. " + "; ".join(errors))
