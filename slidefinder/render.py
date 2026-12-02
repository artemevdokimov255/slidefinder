"""Render slides to images: PowerPoint (Windows) first, LibreOffice as fallback."""
import glob
import logging
import os
import shutil
import subprocess
import tempfile

from . import config

log = logging.getLogger("slidefinder")


class PowerPointRenderer:
    """Drives the user's own PowerPoint via COM, so thumbnails look exactly like the real slides."""

    # COM errors meaning "PowerPoint went away" (user closed it, it crashed, etc.)
    GONE = {-2147023174, -2147023170, -2147417848, -2147417846, -2147220995, -2147221021}

    def __init__(self):
        import pythoncom
        pythoncom.CoInitialize()
        self._started_by_us = False
        self._connect()

    def _connect(self):
        import win32com.client
        try:
            win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception:
            self._started_by_us = True
        self.app = win32com.client.Dispatch("PowerPoint.Application")
        try:
            self.app.DisplayAlerts = 1  # ppAlertsNone
        except Exception:
            pass

    def _is_gone(self, e):
        try:
            return e.args[0] in self.GONE or (len(e.args) > 2 and e.args[2] and e.args[2][5] in self.GONE)
        except Exception:
            return False

    def render(self, path, out_dir, width):
        try:
            return self._render(path, out_dir, width)
        except Exception as e:
            if not self._is_gone(e):
                raise
            log.warning("PowerPoint went away; reconnecting and retrying %s", path)
            import time
            time.sleep(3)
            self._connect()
            return self._render(path, out_dir, width)

    def _render(self, path, out_dir, width):
        # ReadOnly=True, Untitled=False, WithWindow=False: opens invisibly, never modifies the file
        pres = self.app.Presentations.Open(path, True, False, False)
        try:
            w, h = pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight
            height = int(round(width * h / w))
            out = []
            for i in range(1, pres.Slides.Count + 1):
                s = pres.Slides(i)
                p = os.path.join(out_dir, f"{i}.png")
                s.Export(p, "PNG", width, height)
                try:
                    hidden = bool(s.SlideShowTransition.Hidden)
                except Exception:
                    hidden = False
                out.append((i, hidden, p))
            return out
        finally:
            try:
                pres.Close()
            except Exception:
                pass

    def close(self):
        try:
            if self._started_by_us and self.app.Presentations.Count == 0:
                self.app.Quit()
        except Exception:
            pass


def find_soffice():
    for name in ("soffice", "soffice.exe"):
        p = shutil.which(name)
        if p:
            return p
    for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
        if base:
            p = os.path.join(base, "LibreOffice", "program", "soffice.exe")
            if os.path.exists(p):
                return p
    return None


class LibreOfficeRenderer:
    def __init__(self, soffice):
        self.soffice = soffice

    def render(self, path, out_dir, width):
        import pypdfium2 as pdfium
        tmp = tempfile.mkdtemp(prefix="sf_lo_")
        try:
            src = os.path.join(tmp, "deck" + os.path.splitext(path)[1])
            shutil.copy2(path, src)
            flt = 'pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}'
            subprocess.run([self.soffice, "--headless", f"-env:UserInstallation=file:///{tmp.replace(os.sep, '/')}/profile",
                            "--convert-to", flt, "--outdir", tmp, src],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=900, check=False)
            pdfs = glob.glob(os.path.join(tmp, "*.pdf"))
            if not pdfs:
                raise RuntimeError("LibreOffice conversion failed")
            pdf = pdfium.PdfDocument(pdfs[0])
            out = []
            for i in range(len(pdf)):
                page = pdf[i]
                scale = width / page.get_width()
                img = page.render(scale=scale).to_pil()
                p = os.path.join(out_dir, f"{i + 1}.png")
                img.save(p)
                out.append((i + 1, None, p))
            pdf.close()
            return out
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def close(self):
        pass


def get_renderer():
    if config.IS_WINDOWS:
        try:
            return PowerPointRenderer()
        except Exception as e:
            log.warning("PowerPoint not available (%s); trying LibreOffice", e)
    so = find_soffice()
    if so:
        return LibreOfficeRenderer(so)
    log.warning("No renderer available: indexing text only")
    return None
