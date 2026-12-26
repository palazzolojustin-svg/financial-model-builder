"""Render a worksheet range to a PNG so the look of a built model can be checked
against the reference model. Windows + Excel: the range is exported to PDF by Excel
(headless) and rasterised with pypdfium2. Without Excel the picture is made by
LibreOffice, when it is there, from a scratch workbook that holds the range as
figures. That is a look at the page and nothing more: no figure or check depends on it.

Usage: python -m fmb.snapshot <workbook.xlsx> "<Sheet>!A1:T60" <out.png> [scale]
"""
from __future__ import annotations

import os
import sys
import tempfile
from pathlib import Path

# the smallest set of packages that turns a workbook into a page on Ubuntu
SOFFICE_INSTALL = "apt-get update && apt-get install -y --no-install-recommends libreoffice-calc fonts-liberation"


class NoOffice(RuntimeError):
    """There is nothing on this computer to draw the page with."""


def missing_for_a_picture() -> list:
    """The shell lines that install what a picture needs without Excel and this computer lacks: LibreOffice, which makes the
    page, and the two packages that read it (pypdfium2) and write it as a picture (Pillow, which pypdfium2 does not bring)."""
    import shutil
    from importlib.util import find_spec
    out = [] if shutil.which("soffice") or shutil.which("libreoffice") else [SOFFICE_INSTALL]
    packages = [name for module, name in (("pypdfium2", "pypdfium2"), ("PIL", "pillow")) if find_spec(module) is None]
    return out + (["python3 -m pip install --break-system-packages " + " ".join(packages)] if packages else [])


def _figures_only(path: str, sheet: str, rng: str, out_path: str):
    """The one sheet as a workbook of its own, each formula replaced with the result saved in its cell, set to print the
    range on one landscape page. LibreOffice then has nothing to calculate, so it shows the model's own figures."""
    from openpyxl import load_workbook
    from openpyxl.worksheet.properties import PageSetupProperties
    wb, saved = load_workbook(path), load_workbook(path, data_only=True)
    name = next((n for n in wb.sheetnames if n.lower() == sheet.lower()), None)
    if name is None:
        raise ValueError(f"there is no sheet {sheet!r} in {Path(path).name} (it has {', '.join(wb.sheetnames)})")
    ws, figures = wb[name], saved[name]
    formulas = shown = 0
    for row in ws.iter_rows():
        for c in row:
            f = figures[c.coordinate]
            if c.data_type == "f":
                formulas, shown = formulas + 1, shown + (f.value is not None)
            if c.data_type == "f" or f.value != c.value:
                c.value = f.value
    if formulas and not shown:
        raise ValueError(f"{Path(path).name} holds no results yet: run verify or cases on it first, which write them into its cells")
    for other in [n for n in wb.sheetnames if n != name]:
        del wb[other]
    for defined in list(wb.defined_names):
        del wb.defined_names[defined]
    ws.sheet_state = "visible"
    ws.print_title_rows = ws.print_title_cols = None
    ws.print_area = rng
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    for side in ("left", "right", "top", "bottom", "header", "footer"):
        setattr(ws.page_margins, side, 0.14)
    wb.save(out_path)


def _pdf_from_libreoffice(path: str, sheet: str, rng: str, folder: str) -> str:
    import shutil
    import subprocess
    office = shutil.which("soffice") or shutil.which("libreoffice")
    scratch = os.path.join(folder, "page.xlsx")
    _figures_only(path, sheet, rng, scratch)
    # a profile of its own: one that another run holds, or a home folder that cannot be written, stops LibreOffice without a word
    run = subprocess.run([office, "--headless", "--norestore", "-env:UserInstallation=" + Path(folder, "profile").as_uri(),
                          "--convert-to", "pdf", "--outdir", folder, scratch], stdin=subprocess.DEVNULL, capture_output=True, text=True, timeout=180)
    pdf = os.path.join(folder, "page.pdf")
    if not os.path.isfile(pdf):
        raise RuntimeError(f"LibreOffice made no page (exit code {run.returncode}): {(run.stderr or run.stdout or '').strip()[-400:]}")
    return pdf


def _picture_without_excel(path: str, sheet: str, rng: str, out_png: str, scale: float) -> str:
    missing = missing_for_a_picture()
    if missing:
        raise NoOffice("snapshot needs LibreOffice, pypdfium2 and Pillow where there is no Excel, and not all of them are installed. It is only a look "
                       "at the page: no check needs it. To have it: " + " && ".join(missing))
    with tempfile.TemporaryDirectory() as folder:
        pdf_path = _pdf_from_libreoffice(path, sheet, rng, folder)
        import pypdfium2 as pdfium
        pdf = pdfium.PdfDocument(pdf_path)
        try:
            pdf[0].render(scale=scale).to_pil().save(out_png)
        finally:
            pdf.close()
    return out_png


def snapshot(path: str, ref: str, out_png: str, scale: float = 2.0) -> str:
    from .sheet_session import uses_excel

    if not uses_excel():
        sheet, rng = ref.rsplit("!", 1)
        return _picture_without_excel(str(Path(path).resolve()), sheet.strip("'"), rng, str(Path(out_png).resolve()), scale)

    import pypdfium2 as pdfium

    from .excel import ExcelSession

    path = str(Path(path).resolve())
    out_png = str(Path(out_png).resolve())
    sheet, rng = ref.split("!", 1)
    pdf_path = os.path.join(tempfile.gettempdir(), f"fmb_snap_{os.getpid()}.pdf")
    with ExcelSession(path, read_only=True) as xl:
        ws = xl.wb.Worksheets(sheet.strip("'"))
        ps = ws.PageSetup
        ps.PrintArea = rng
        ps.Zoom = False
        ps.FitToPagesWide = 1
        ps.FitToPagesTall = 1
        ps.Orientation = 2  # landscape
        ps.LeftMargin = ps.RightMargin = ps.TopMargin = ps.BottomMargin = 10
        ws.ExportAsFixedFormat(0, pdf_path)  # xlTypePDF
        ps = ws = None
    pdf = pdfium.PdfDocument(pdf_path)
    page = pdf[0]
    img = page.render(scale=scale).to_pil()
    img.save(out_png)
    try:
        os.remove(pdf_path)
    except OSError:
        pass
    return out_png


if __name__ == "__main__":
    p, ref, out = sys.argv[1:4]
    sc = float(sys.argv[4]) if len(sys.argv) > 4 else 2.0
    print(snapshot(p, ref, out, sc))
