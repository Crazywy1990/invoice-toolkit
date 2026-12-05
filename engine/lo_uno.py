"""Thin LibreOffice (UNO) wrapper: edit an .xls in place-format, recalc, save, export PDF."""
from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
import time
from datetime import date
from pathlib import Path

import uno
from com.sun.star.beans import PropertyValue

SOFFICE = shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice"


def _props(**kw):
    out = []
    for k, v in kw.items():
        p = PropertyValue()
        p.Name, p.Value = k, v
        out.append(p)
    return tuple(out)


def excel_serial(d: date) -> float:
    return float((d - date(1899, 12, 30)).days)


class Office:
    def __init__(self):
        self.profile = tempfile.mkdtemp(prefix="lo_profile_")
        self.port = 2002 + os.getpid() % 1000
        self.proc = subprocess.Popen(
            [SOFFICE, "--headless", "--invisible", "--nologo", "--norestore",
             f"-env:UserInstallation=file://{self.profile}",
             f"--accept=socket,host=127.0.0.1,port={self.port};urp;"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        for _ in range(60):
            try:
                ctx = resolver.resolve(f"uno:socket,host=127.0.0.1,port={self.port};urp;StarOffice.ComponentContext")
                break
            except Exception:
                time.sleep(0.5)
        else:
            raise RuntimeError("LibreOffice did not start")
        self.desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)

    def open(self, path: Path):
        return self.desktop.loadComponentFromURL(uno.systemPathToFileUrl(str(Path(path).resolve())),
                                                 "_blank", 0, _props(Hidden=True))

    def close(self):
        try:
            self.desktop.terminate()
        except Exception:
            pass
        self.proc.wait(timeout=30)
        shutil.rmtree(self.profile, ignore_errors=True)

    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.close()

    # ---------------------------------------------------------------- calc
    def read_cells(self, xls: Path, cells: list[str]) -> dict[str, float]:
        doc = self.open(xls)
        try:
            doc.calculateAll()
            sh = doc.Sheets.getByIndex(0)
            return {c: sh.getCellRangeByName(c).getValue() for c in cells}
        finally:
            doc.close(True)

    def fill_xls(self, template: Path, out_xls: Path, out_pdf: Path, values: dict):
        """values: cell -> number | date | str. Formatting of the template is kept."""
        doc = self.open(template)
        try:
            sh = doc.Sheets.getByIndex(0)
            for cell, v in values.items():
                c = sh.getCellRangeByName(cell)
                if isinstance(v, date):
                    c.setValue(excel_serial(v))
                elif isinstance(v, (int, float)):
                    c.setValue(float(v))
                elif isinstance(v, str) and v.startswith("="):
                    c.setFormula(v)
                else:
                    c.setString(str(v))
            doc.calculateAll()
            out_xls.parent.mkdir(parents=True, exist_ok=True)
            doc.storeToURL(uno.systemPathToFileUrl(str(out_xls.resolve())),
                           _props(FilterName="MS Excel 97", Overwrite=True))
            doc.storeToURL(uno.systemPathToFileUrl(str(out_pdf.resolve())),
                           _props(FilterName="calc_pdf_Export", Overwrite=True))
            return {k: sh.getCellRangeByName(k).getValue() for k in values}
        finally:
            doc.close(True)

    def computed(self, xls: Path, cells: list[str]) -> dict[str, float]:
        return self.read_cells(xls, cells)

    # ---------------------------------------------------------------- writer
    def to_pdf(self, src: Path, out_pdf: Path):
        doc = self.open(src)
        try:
            doc.storeToURL(uno.systemPathToFileUrl(str(out_pdf.resolve())),
                           _props(FilterName="writer_pdf_Export", Overwrite=True))
        finally:
            doc.close(True)
