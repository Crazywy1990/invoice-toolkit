"""Office backends: fill the summary sheet and turn documents into PDFs.

OfficeBackend      - Microsoft Excel + Word on the laptop (Mac or Windows) via xlwings / docx2pdf.
                     Output looks exactly like Excel/Word print it (fonts, signature, footers).
LibreOfficeBackend - fallback when Office isn't installed (needs LibreOffice's Python 'uno').
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
from datetime import date, datetime
from pathlib import Path


class BackendError(RuntimeError):
    pass


def _mac_sandbox_dir(bundle_id: str) -> Path | None:
    """Mac Office apps are sandboxed: they may not create new files in folders they weren't
    granted (e.g. iCloud Drive), but can always write inside their own container."""
    if sys.platform != "darwin":
        return None
    d = Path.home() / "Library" / "Containers" / bundle_id / "Data" / "tmp" / "invoice-toolkit"
    try:
        d.mkdir(parents=True, exist_ok=True)
        return d
    except Exception:
        return None


def _move(src: Path, dst: Path):
    dst.parent.mkdir(parents=True, exist_ok=True)
    if dst.exists():
        dst.unlink()
    shutil.move(str(src), str(dst))


class OfficeBackend:
    name = "Microsoft Excel + Word"

    def __init__(self):
        import xlwings  # noqa: F401
        import docx2pdf  # noqa: F401

    @staticmethod
    def _com_init():
        if sys.platform == "win32":      # Office COM calls from the web server's worker thread
            import pythoncom
            pythoncom.CoInitialize()

    def fill_xls(self, template: Path, out_xls: Path, out_pdf: Path, values: dict):
        import xlwings as xw
        self._com_init()
        out_xls.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(template, out_xls)           # edit a copy in place -> keeps .xls format + images
        # Mac Excel is a single app: reuse it if open and never quit it (would close the user's files).
        # Windows: use a private hidden instance and quit only that one.
        reuse = sys.platform == "darwin" and xw.apps.count > 0
        app = xw.apps.active if reuse else xw.App(visible=False, add_book=False)
        try:
            try:
                app.display_alerts = False
            except Exception:
                pass
            wb = app.books.open(str(out_xls))
            if sys.platform == "win32":
                try:
                    wb.api.CheckCompatibility = False
                except Exception:
                    pass
            sh = wb.sheets[0]
            for cell, v in values.items():
                rng = sh.range(cell)
                if isinstance(v, str) and v.startswith("="):
                    rng.formula = v
                elif isinstance(v, date):
                    # write Excel's own date number: no time-zone conversion can shift the day
                    rng.value = float((date(v.year, v.month, v.day) - date(1899, 12, 30)).days)
                else:
                    rng.value = v
            app.calculate()
            wb.save()
            box = _mac_sandbox_dir("com.microsoft.Excel")
            if box:
                tmp_pdf = box / "summary.pdf"
                if tmp_pdf.exists():
                    tmp_pdf.unlink()
                wb.to_pdf(str(tmp_pdf))
                wb.close()
                _move(tmp_pdf, out_pdf)
            else:
                wb.to_pdf(str(out_pdf))
                wb.close()
        except Exception as e:  # pragma: no cover - depends on local Office
            raise BackendError(f"Excel could not fill/export the summary sheet: {e}") from e
        finally:
            if not reuse:
                try:
                    app.quit()
                except Exception:
                    pass

    def doc_to_pdf(self, docx_path: Path, pdf_path: Path):
        from docx2pdf import convert
        self._com_init()
        try:
            # keep Word open if the user already had it open (docx2pdf would otherwise quit it)
            box = _mac_sandbox_dir("com.microsoft.Word")
            if box:
                tmp_docx, tmp_pdf = box / "report.docx", box / "report.pdf"
                for f in (tmp_docx, tmp_pdf):
                    if f.exists():
                        f.unlink()
                shutil.copy2(docx_path, tmp_docx)
                convert(str(tmp_docx), str(tmp_pdf), keep_active=_word_running())
                _move(tmp_pdf, pdf_path)
                tmp_docx.unlink(missing_ok=True)
            else:
                convert(str(docx_path), str(pdf_path), keep_active=_word_running())
        except Exception as e:  # pragma: no cover
            raise BackendError(f"Word could not export the progress report: {e}") from e
        if not pdf_path.exists():
            raise BackendError("Word did not produce the progress report PDF.")


def _word_running() -> bool:
    try:
        if sys.platform == "darwin":
            return subprocess.run(["pgrep", "-x", "Microsoft Word"], capture_output=True).returncode == 0
        if sys.platform == "win32":
            out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE"], capture_output=True, text=True).stdout
            return "WINWORD.EXE" in out.upper()
    except Exception:
        pass
    return True   # unsure -> don't quit Word


class LibreOfficeBackend:
    name = "LibreOffice"

    def __init__(self):
        from .lo_uno import Office
        self._office = Office()

    def fill_xls(self, template: Path, out_xls: Path, out_pdf: Path, values: dict):
        self._office.fill_xls(template, out_xls, out_pdf, values)

    def doc_to_pdf(self, docx_path: Path, pdf_path: Path):
        self._office.to_pdf(docx_path, pdf_path)

    def close(self):
        self._office.close()


def get_backend():
    want = os.environ.get("INVOICE_BACKEND", "").lower()
    errors = []
    order = ["office", "libreoffice"] if sys.platform in ("darwin", "win32") else ["libreoffice", "office"]
    if want:
        order = [want]
    for kind in order:
        try:
            return OfficeBackend() if kind == "office" else LibreOfficeBackend()
        except Exception as e:
            errors.append(f"{kind}: {e}")
    raise BackendError("No way to make PDFs on this computer. Install Microsoft Office (Excel + Word) "
                       "or LibreOffice. Details: " + "; ".join(errors))
