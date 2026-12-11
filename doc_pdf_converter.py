"""
Doc <-> PDF Converter (with OCR)
--------------------------------
One window, many tasks (drag and drop files or folders onto it):

  Convert   Auto (mixed files) | Office -> PDF (Word, Excel, PowerPoint, RTF) | PDF -> Word |
            Scanned PDF -> Searchable PDF | Images -> PDF | PDF -> Images
  PDF tools Merge | Split | Rotate | Delete pages | Reorder pages | Compress | Remove password

Highlights: parallel OCR, password prompts for protected PDFs, cancel button, remembered
settings, retry of failed files, overwrite or auto-rename, open the output folder when done,
and a saveable log.

Python packages:
    pip install customtkinter pymupdf python-docx pytesseract pillow pywin32 tkinterdnd2
    pip install pdf2docx      # keeps tables/columns when converting digital PDFs to Word
    (tkinterdnd2 is optional: without it the app works, just without drag and drop)
    (pdf2docx is optional: without it, digital PDFs are converted with a simpler built-in
     converter that keeps text, bold/italic and images but not tables or column layout)

External programs:
    * Tesseract OCR   (needed for OCR; NOT bundled with the app. The app looks for it on the
                       PATH first, then in the default install folders, and shows a warning
                       if it is missing. Install extra language packs for Hindi/Malayalam etc.)
        Windows: https://github.com/UB-Mannheim/tesseract/wiki
        macOS:   brew install tesseract tesseract-lang
        Linux:   sudo apt install tesseract-ocr tesseract-ocr-hin tesseract-ocr-mal
    * Microsoft Office (Windows only; Word, Excel and PowerPoint are used for Office -> PDF)
"""

import io
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import webbrowser
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from contextlib import contextmanager
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

# A --windowed PyInstaller build has no console, so stdout/stderr are None and any
# library that prints or logs would crash with "'NoneType' object has no attribute 'write'".
for _name in ("stdout", "stderr"):
    if getattr(sys, _name) is None:
        setattr(sys, _name, open(os.devnull, "w"))

try:
    import pymupdf as fitz  # PyMuPDF (newer name)
except ImportError:
    import fitz

try:  # optional: layout-preserving PDF -> Word (makes the exe much larger)
    from pdf2docx import Converter as Pdf2DocxConverter

    HAS_PDF2DOCX = True
except ImportError:
    HAS_PDF2DOCX = False

try:  # optional: drag and drop support
    from tkinterdnd2 import DND_FILES, TkinterDnD

    HAS_DND = True
except ImportError:
    HAS_DND = False

# ----------------------------------------------------------------------------
# Constants
# ----------------------------------------------------------------------------
WORD_EXT = (".doc", ".docx", ".docm", ".rtf", ".odt")
EXCEL_EXT = (".xls", ".xlsx", ".xlsm", ".xlsb")
PPT_EXT = (".ppt", ".pptx", ".pptm", ".pps", ".ppsx")
OFFICE_EXT = WORD_EXT + EXCEL_EXT + PPT_EXT
PDF_EXT = (".pdf",)
IMAGE_EXT = (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".gif", ".webp")
ALL_EXT = OFFICE_EXT + PDF_EXT + IMAGE_EXT

OCR_DPI = 300
OCR_TIMEOUT = 300  # seconds per page

# (label shown in the Task menu, internal key, accepted file types, file-dialog label)
TASKS = [
    ("Auto (mixed files)", "auto", ALL_EXT, "Supported files"),
    ("Office → PDF  (Word, Excel, PowerPoint)", "office", OFFICE_EXT, "Office documents"),
    ("PDF → Word", "pdf2word", PDF_EXT, "PDF files"),
    ("Scanned PDF → Searchable PDF", "searchable", PDF_EXT, "PDF files"),
    ("Images → PDF", "img2pdf", IMAGE_EXT, "Images"),
    ("PDF → Images", "pdf2img", PDF_EXT, "PDF files"),
    ("Merge PDFs", "merge", PDF_EXT, "PDF files"),
    ("Split PDF", "split", PDF_EXT, "PDF files"),
    ("Rotate pages", "rotate", PDF_EXT, "PDF files"),
    ("Delete pages", "delete", PDF_EXT, "PDF files"),
    ("Reorder pages", "reorder", PDF_EXT, "PDF files"),
    ("Compress PDF", "compress", PDF_EXT, "PDF files"),
    ("Remove PDF password", "unlock", PDF_EXT, "PDF files"),
]
TASK_LABELS = [t[0] for t in TASKS]
TASK_BY_LABEL = {t[0]: t for t in TASKS}
TASK_BY_KEY = {t[1]: t for t in TASKS}

OCR_TASKS = {"auto", "pdf2word", "searchable", "img2pdf"}


class Cancelled(Exception):
    pass


class PasswordSkipped(Exception):
    pass


# ----------------------------------------------------------------------------
# Settings (remembered between runs)
# ----------------------------------------------------------------------------
def settings_path() -> Path:
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    return Path(base) / "DocPDFConverter" / "settings.json"


def load_settings() -> dict:
    try:
        data = json.loads(settings_path().read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(data: dict):
    try:
        p = settings_path()
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass  # never let a settings problem break the app


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------
def unique_path(path: Path) -> Path:
    """Return a path that doesn't overwrite an existing file."""
    if not path.exists():
        return path
    i = 1
    while True:
        candidate = path.with_name(f"{path.stem} ({i}){path.suffix}")
        if not candidate.exists():
            return candidate
        i += 1


def unique_dir(path: Path) -> Path:
    if not path.exists():
        return path
    i = 1
    while True:
        candidate = path.with_name(f"{path.name} ({i})")
        if not candidate.exists():
            return candidate
        i += 1


@contextmanager
def staged(final: Path):
    """
    Yield a temporary path to write to; on success it replaces `final`. A failed or
    cancelled conversion therefore never leaves a half-written (or overwritten) file.
    """
    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d) / final.name
        yield tmp
        final.parent.mkdir(parents=True, exist_ok=True)
        try:
            os.replace(tmp, final)
        except OSError:  # e.g. different drive
            if final.exists():
                final.unlink()
            shutil.move(str(tmp), str(final))


def human_size(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024


def open_folder(path: Path):
    try:
        if sys.platform == "win32":
            os.startfile(str(path))  # noqa
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception:
        pass


_CONTROL_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_TOKEN = re.compile(r"(\d+|last|end)(?:-(\d+|last|end))?")


def _tokens(spec: str):
    spec = spec.replace("–", "-").replace("—", "-")
    spec = re.sub(r"\s*-\s*", "-", spec.strip())
    for tok in re.split(r"[,;\s]+", spec):
        if tok:
            m = _TOKEN.fullmatch(tok.lower())
            if not m:
                raise ValueError(f"'{tok}' is not a valid page or range")
            yield m


def check_spec_syntax(spec: str):
    """Validate a page list like '1-3, 7, last' without knowing the page count."""
    if not list(_tokens(spec)):
        raise ValueError("enter at least one page")


def parse_groups(spec: str, n: int) -> list[list[int]]:
    """'1-3, 7, 9-5' -> [[0,1,2],[6],[8,7,6,5,4]] (zero-based, one list per token)."""

    def val(x):
        v = n if x in ("last", "end") else int(x)
        if not 1 <= v <= n:
            raise ValueError(f"page {v} is out of range (this PDF has {n} pages)")
        return v

    groups = []
    for m in _tokens(spec):
        a = val(m.group(1))
        b = val(m.group(2)) if m.group(2) else a
        groups.append(list(range(a - 1, b)) if a <= b else list(range(a - 1, b - 2, -1)))
    return groups


def parse_pages(spec: str, n: int, ordered: bool = False) -> list[int]:
    flat = [p for g in parse_groups(spec, n) for p in g]
    return flat if ordered else sorted(set(flat))


TESSERACT_DOWNLOAD_URL = "https://github.com/UB-Mannheim/tesseract/wiki"
TESSERACT_MISSING_MSG = (
    "Tesseract OCR was not found on this computer (checked the PATH and the default install folders).\n\n"
    "OCR features (scanned PDFs, images, Force OCR) need it. Download and install Tesseract, "
    "and tick the language packs you need (e.g. Hindi, Malayalam) during setup, then restart this app.\n\n"
    f"Download: {TESSERACT_DOWNLOAD_URL}"
)


def configure_tesseract() -> bool:
    """Point pytesseract at an installed Tesseract: the PATH first, then the default install folders."""
    import pytesseract

    # 1) On the PATH (environment)
    found = shutil.which("tesseract")
    if found:
        pytesseract.pytesseract.tesseract_cmd = found
        return True

    # 2) Default install locations
    candidates = [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        "/opt/homebrew/bin/tesseract",
        "/usr/local/bin/tesseract",
        "/usr/bin/tesseract",
    ]
    local = os.environ.get("LOCALAPPDATA")  # per-user installs
    if local:
        candidates.insert(2, os.path.join(local, "Programs", "Tesseract-OCR", "tesseract.exe"))
    for p in candidates:
        if os.path.exists(p):
            pytesseract.pytesseract.tesseract_cmd = p
            return True
    return False


def add_text(docx_doc, text: str, keep_breaks: bool):
    """Add OCR/extracted text to a python-docx Document."""
    text = _CONTROL_CHARS.sub("", text)
    if keep_breaks:  # one paragraph per line: good for poetry and drama
        for line in text.splitlines():
            docx_doc.add_paragraph(line)
    else:  # reflow lines into paragraphs split on blank lines
        for block in re.split(r"\n\s*\n", text):
            block = " ".join(l.strip() for l in block.splitlines()).strip()
            if block:
                docx_doc.add_paragraph(block)


# ----------------------------------------------------------------------------
# Conversion context, passwords, Office automation
# ----------------------------------------------------------------------------
class PasswordStore:
    """Remembers passwords that worked in this batch, and asks the user for new ones."""

    def __init__(self, ask):
        self.ask = ask  # callable(filename, attempt) -> str | None
        self.known: list[str] = []


class Ctx:
    """Everything a conversion function needs, so signatures stay short."""

    def __init__(self, settings, log, progress, cancel, ask_password):
        self.s = settings
        self.log = log
        self._progress = progress
        self.cancel = cancel
        self.pw = PasswordStore(ask_password)
        self.office = OfficeApps()
        self.out_dir: Path | None = settings["out_dir"]
        self.overwrite: bool = settings["overwrite"]
        self.workers = resolve_workers(settings.get("threads", "Auto"))
        self.base = 0
        self.total = 1
        self._tess_ok = False

    def check_cancel(self):
        if self.cancel.is_set():
            raise Cancelled()

    def progress(self, frac: float):
        """frac = progress (0..1) within the item currently being processed."""
        self._progress((self.base + max(0.0, min(1.0, frac))) / self.total)

    def out_file(self, src: Path, suffix: str, ext: str) -> Path:
        d = self.out_dir or src.parent
        p = d / f"{src.stem}{suffix}{ext}"
        return p if self.overwrite else unique_path(p)

    def out_folder(self, src: Path, suffix: str) -> Path:
        d = self.out_dir or src.parent
        p = d / f"{src.stem}{suffix}"
        return p if self.overwrite else unique_dir(p)

    def need_tesseract(self):
        if not self._tess_ok:
            if not configure_tesseract():
                raise RuntimeError(TESSERACT_MISSING_MSG)
            self._tess_ok = True

    def close(self):
        self.office.close()


def resolve_workers(choice) -> int:
    if str(choice).isdigit():
        return max(1, int(choice))
    return max(1, min(os.cpu_count() or 2, 8))


def open_pdf(ctx: Ctx, path: Path):
    """Open a PDF; if it needs a password, try known ones, then ask the user (3 tries)."""
    doc = fitz.open(str(path))
    if not doc.needs_pass:
        return doc
    for pw in ctx.pw.known:
        if doc.authenticate(pw):
            return doc
    for attempt in range(3):
        pw = ctx.pw.ask(path.name, attempt)
        if pw is None:
            doc.close()
            raise PasswordSkipped(f"password required for {path.name} (skipped)")
        if doc.authenticate(pw):
            if pw not in ctx.pw.known:
                ctx.pw.known.append(pw)
            return doc
    doc.close()
    raise RuntimeError("wrong password (3 attempts)")


def is_protected(doc) -> bool:
    """
    True if the PDF has a password or usage restrictions. PyMuPDF clears `is_encrypted` once a
    password has been accepted, but the encryption stays visible in the metadata.
    NOTE: never read `doc.needs_pass` after authenticating: it wipes the decryption keys.
    """
    return bool(doc.is_encrypted or (doc.metadata or {}).get("encryption"))


def note_protected(ctx: Ctx, doc):
    """Saving always writes an unprotected copy, so say so."""
    if is_protected(doc):
        ctx.log("  note: the source is protected (password or restrictions); the result is not")


class OfficeApps:
    """
    Drives Microsoft Word, Excel and PowerPoint through COM (Windows only). Each program is
    started once, on first use, and reused for the whole batch.
    """

    def __init__(self):
        self.apps = {}
        self._com = False

    def _init_com(self):
        if self._com:
            return
        if sys.platform != "win32":
            raise RuntimeError("Office → PDF needs Microsoft Office, which is only available on Windows here.")
        try:
            import pythoncom
        except ImportError as e:
            raise RuntimeError("The pywin32 package is missing. Run: pip install pywin32") from e
        pythoncom.CoInitialize()  # required because conversion runs in a worker thread
        self._com = True

    def _app(self, kind):
        if kind in self.apps:
            return self.apps[kind]
        self._init_com()
        import win32com.client

        prog_id = {"word": "Word.Application", "excel": "Excel.Application",
                   "powerpoint": "PowerPoint.Application"}[kind]
        try:
            app = win32com.client.DispatchEx(prog_id)  # separate instance
        except Exception as e:
            raise RuntimeError(f"Could not start Microsoft {kind.title()}. Is it installed?") from e
        try:
            if kind != "powerpoint":  # PowerPoint can't be hidden this way; its files open windowless
                app.Visible = False
            app.DisplayAlerts = 0 if kind == "word" else False
        except Exception:
            pass
        self.apps[kind] = app
        return app

    def convert(self, kind: str, src: Path, dst: Path):
        app = self._app(kind)
        path, out = str(src.resolve()), str(dst.resolve())
        if kind == "word":
            doc = app.Documents.Open(path, ConfirmConversions=False, ReadOnly=True,
                                     AddToRecentFiles=False, NoEncodingDialog=True)
            try:
                doc.ExportAsFixedFormat(OutputFileName=out, ExportFormat=17)  # 17 = PDF
            finally:
                doc.Close(False)
        elif kind == "excel":
            wb = app.Workbooks.Open(path, UpdateLinks=0, ReadOnly=True)
            try:
                wb.ExportAsFixedFormat(0, out)  # 0 = PDF
            finally:
                wb.Close(False)
        else:
            pres = app.Presentations.Open(path, ReadOnly=True, Untitled=False, WithWindow=False)
            try:
                pres.SaveAs(out, 32)  # 32 = PDF
            finally:
                pres.Close()

    def close(self):
        for kind, app in self.apps.items():
            try:
                app.Quit(0) if kind == "word" else app.Quit()
            except Exception:
                pass
        self.apps.clear()
        if self._com:
            import pythoncom

            pythoncom.CoUninitialize()
            self._com = False


# ----------------------------------------------------------------------------
# OCR (parallel)
# ----------------------------------------------------------------------------
def ocr_pages(ctx: Ctx, doc, indices, lang: str, as_pdf: bool, tmp_dir=None, on_done=None) -> dict:
    """
    OCR the given pages in parallel. Pages are rendered one at a time (MuPDF isn't thread-safe)
    and handed to a pool of Tesseract processes. Returns {page_index: text | single-page-PDF bytes}.
    """
    import pytesseract
    from PIL import Image

    ctx.need_tesseract()
    workers = ctx.workers
    if workers > 1:
        os.environ["OMP_THREAD_LIMIT"] = "1"  # avoid every Tesseract also multi-threading itself

    def job(i, img):
        if as_pdf:
            jpg = os.path.join(tmp_dir, f"p{i}.jpg")
            img.save(jpg, "JPEG", quality=85, dpi=(OCR_DPI, OCR_DPI))
            return pytesseract.image_to_pdf_or_hocr(jpg, extension="pdf", lang=lang, timeout=OCR_TIMEOUT)
        return pytesseract.image_to_string(img, lang=lang, timeout=OCR_TIMEOUT)

    results, pending, finished = {}, {}, 0
    total = len(indices)

    def drain(limit):
        nonlocal finished
        while len(pending) > limit:
            done, _ = wait(list(pending), return_when=FIRST_COMPLETED)
            for fut in done:
                results[pending.pop(fut)] = fut.result()  # re-raises a worker's error
                finished += 1
                if on_done:
                    on_done(finished, total)

    with ThreadPoolExecutor(max_workers=workers) as ex:
        try:
            for i in indices:
                ctx.check_cancel()
                drain(workers * 2 - 1)  # keep at most 2x workers pages in memory
                pix = doc[i].get_pixmap(dpi=OCR_DPI, alpha=False)
                img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                pending[ex.submit(job, i, img)] = i
            drain(0)
        except BaseException:
            for fut in pending:
                fut.cancel()
            raise
    return results


def searchable_doc(ctx: Ctx, doc, force: bool, lang: str, tmp_dir, on_done=None):
    """Return (new_doc, pages_ocrd): a copy of `doc` where scanned pages gain an invisible text layer."""
    n = len(doc)
    has_text = [len(p.get_text().strip()) > 20 for p in doc]
    need = [i for i in range(n) if force or not has_text[i]]
    results = ocr_pages(ctx, doc, need, lang, True, tmp_dir, on_done) if need else {}
    out = fitz.open()
    for i in range(n):
        if i in results:
            new = out.new_page(width=doc[i].rect.width, height=doc[i].rect.height)
            ocr_doc = fitz.open("pdf", results[i])
            new.show_pdf_page(new.rect, ocr_doc, 0)  # scale to the original page size
            ocr_doc.close()
        else:
            out.insert_pdf(doc, from_page=i, to_page=i)  # already searchable
    return out, len(need)


# ----------------------------------------------------------------------------
# Convert tasks
# ----------------------------------------------------------------------------
def office_to_pdf(ctx: Ctx, src: Path):
    ext = src.suffix.lower()
    kind = "word" if ext in WORD_EXT else "excel" if ext in EXCEL_EXT else "powerpoint"
    final = ctx.out_file(src, "", ".pdf")
    ctx.log(f"  converting with Microsoft {kind.title()}")
    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td) / "out.pdf"
        ctx.office.convert(kind, src, tmp)
        if not tmp.exists():
            raise RuntimeError(f"{kind.title()} did not produce a PDF.")
        final.parent.mkdir(parents=True, exist_ok=True)
        if final.exists():
            final.unlink()
        shutil.move(str(tmp), str(final))
    return [final]


def _span_style(sp):
    font = sp["font"].lower()
    bold = bool(sp["flags"] & 16) or "bold" in font or "black" in font
    italic = bool(sp["flags"] & 2) or "italic" in font or "oblique" in font
    return round(sp["size"] * 2) / 2, bold, italic, bool(sp["flags"] & 1)  # size, bold, italic, superscript


def _add_runs(para, runs):
    from docx.shared import Pt

    for text, (size, bold, italic, sup) in runs:
        text = _CONTROL_CHARS.sub("", text)
        if not text:
            continue
        r = para.add_run(text)
        r.bold, r.italic = bold or None, italic or None
        if 4 <= size <= 72:
            r.font.size = Pt(size)
        if sup:
            r.font.superscript = True


def add_page_simple(out, page, keep_breaks: bool):
    """
    Built-in converter for pages with a text layer (used when pdf2docx isn't installed).
    Keeps text, bold/italic, font size, superscripts and images in reading order.
    Tables become plain text, columns follow the PDF's internal order, and positions are not kept.
    """
    from docx.shared import Pt

    data = page.get_text("dict")  # not sorted: the PDF's own order usually matches reading order
    for block in data["blocks"]:
        if block["type"] == 1:  # image
            x0, _, x1, _ = block["bbox"]
            if x1 - x0 < 15:  # skip rules, bullets and tiny icons
                continue
            try:
                out.add_picture(io.BytesIO(block["image"]), width=Pt(min(x1 - x0, page.rect.width - 108)))
            except Exception:
                pass  # unsupported image format: skip it rather than fail the page
            continue

        lines = []
        for line in block.get("lines", []):
            runs = [(sp["text"], _span_style(sp)) for sp in line["spans"] if sp["text"]]
            if runs:
                lines.append(runs)
        if not lines:
            continue

        if keep_breaks:  # one paragraph per line
            for runs in lines:
                _add_runs(out.add_paragraph(), runs)
            continue

        merged = []  # join the block's lines into one paragraph
        for i, runs in enumerate(lines):
            runs = list(runs)
            if i < len(lines) - 1:
                last_text, last_style = runs[-1]
                next_first = lines[i + 1][0][0]
                if last_text.rstrip().endswith("-") and next_first[:1].islower():
                    runs[-1] = (last_text.rstrip()[:-1], last_style)  # undo line-end hyphenation
                else:
                    runs.append((" ", last_style))
            merged.extend(runs)
        _add_runs(out.add_paragraph(), merged)


def pdf_to_word(ctx: Ctx, src: Path):
    """
    ocr_mode: "Auto"      -> text PDFs keep their layout (pdf2docx, full build only); scanned pages are OCR'd
              "Force OCR" -> every page is rasterised and OCR'd
              "Off"       -> never OCR
    """
    ocr_mode, lang, keep = ctx.s["ocr_mode"], ctx.s["lang"], ctx.s["keep_breaks"]
    final = ctx.out_file(src, "", ".docx")
    doc = open_pdf(ctx, src)
    try:
        n = len(doc)
        note_protected(ctx, doc)
        has_text = [len(p.get_text().strip()) > 20 for p in doc]

        # Full build: fully digital PDF -> layout-preserving conversion
        if HAS_PDF2DOCX and ocr_mode != "Force OCR" and all(has_text):
            ctx.log("  text layer found, converting with layout preserved")
            with tempfile.TemporaryDirectory() as td:
                source = src
                if is_protected(doc):  # pdf2docx needs a file it can open without a password
                    source = Path(td) / "unlocked.pdf"
                    doc.save(str(source), encryption=fitz.PDF_ENCRYPT_NONE)
                doc.close()
                with staged(final) as tmp:
                    cv = Pdf2DocxConverter(str(source))
                    try:
                        cv.convert(str(tmp))
                    finally:
                        cv.close()
            return [final]

        # Page-by-page path (scanned or mixed PDFs, or pdf2docx not installed)
        use_ocr = ocr_mode in ("Auto", "Force OCR")
        need = [i for i in range(n) if ocr_mode == "Force OCR" or not has_text[i]]
        texts = {}
        if use_ocr and need:
            ctx.log(f"  running OCR ({lang}) on {len(need)} page(s) with {ctx.workers} thread(s)")
            texts = ocr_pages(ctx, doc, need, lang, False, None,
                              lambda k, t: ctx.progress(0.9 * k / t))
        elif need and not any(has_text):
            ctx.log("  no text layer and OCR is off: output will be empty")
        if not HAS_PDF2DOCX and any(has_text) and ocr_mode != "Force OCR":
            ctx.log("  pdf2docx not installed: text, bold/italic and images kept; tables and columns simplified")

        from docx import Document
        from docx.shared import Pt

        out = Document()
        first = doc[0].rect  # match the first page's size, with 0.75-inch margins
        sec = out.sections[0]
        sec.page_width, sec.page_height = Pt(first.width), Pt(first.height)
        sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Pt(54)

        base = 0.9 if texts else 0.0
        for i, page in enumerate(doc):
            ctx.check_cancel()
            if i in texts:
                add_text(out, texts[i], keep)
            elif ocr_mode != "Force OCR" and has_text[i]:
                add_page_simple(out, page, keep)
            if i < n - 1:
                out.add_page_break()
            ctx.progress(base + (1 - base) * (i + 1) / n)
        with staged(final) as tmp:
            out.save(str(tmp))
        return [final]
    finally:
        if not doc.is_closed:
            doc.close()


def pdf_to_searchable(ctx: Ctx, src: Path):
    """
    Add an invisible OCR text layer so a scanned PDF becomes searchable/selectable.
    "Auto": pages that already have text are copied untouched; "Force OCR": every page is redone.
    Scanned pages are re-encoded as JPEG (300 DPI) with Tesseract's text layer on top.
    """
    lang = ctx.s["lang"]
    final = ctx.out_file(src, "_searchable", ".pdf")
    doc = open_pdf(ctx, src)
    out = None
    try:
        note_protected(ctx, doc)
        ctx.log(f"  running OCR ({lang}) with {ctx.workers} thread(s)")
        with tempfile.TemporaryDirectory() as td:
            out, count = searchable_doc(ctx, doc, ctx.s["ocr_mode"] == "Force OCR", lang, td,
                                        lambda k, t: ctx.progress(0.95 * k / t))
        n = len(doc)
        if count == 0:
            ctx.log("  every page already had text; nothing needed OCR (use Force OCR to redo)")
        else:
            ctx.log(f"  OCR'd {count} of {n} page(s)")
        with staged(final) as tmp:
            out.save(str(tmp), garbage=3, deflate=True)
        return [final]
    finally:
        if out is not None:
            out.close()
        if not doc.is_closed:
            doc.close()


def iter_image_frames(path: Path):
    """Yield (jpeg_bytes, (w, h), dpi) for every frame of an image file (multi-page TIFFs included)."""
    from PIL import Image, ImageOps, ImageSequence

    with Image.open(path) as im:
        try:
            dpi = float(im.info.get("dpi", (0, 0))[0] or 0)
        except (TypeError, ValueError):
            dpi = 0.0
        for frame in ImageSequence.Iterator(im):
            fr = ImageOps.exif_transpose(frame.copy())
            if fr.mode in ("RGBA", "LA") or (fr.mode == "P" and "transparency" in fr.info):
                rgba = fr.convert("RGBA")
                bg = Image.new("RGB", rgba.size, "white")
                bg.paste(rgba, mask=rgba.split()[-1])
                fr = bg
            elif fr.mode not in ("RGB", "L"):
                fr = fr.convert("RGB")
            buf = io.BytesIO()
            fr.save(buf, "JPEG", quality=90)
            yield buf.getvalue(), fr.size, dpi


def images_to_pdf(ctx: Ctx, files):
    s = ctx.s
    combine = s["img_combine"] and len(files) > 1
    a4 = s["img_page"].startswith("A4")
    first = files[0]
    final = ctx.out_file(first, "_combined" if combine else "", ".pdf")
    searchable = s["img_searchable"]
    out = fitz.open()
    result = None
    try:
        for k, f in enumerate(files):
            ctx.check_cancel()
            for data, (w, h), dpi in iter_image_frames(f):
                if a4:
                    pw, ph = (595.0, 842.0) if h >= w else (842.0, 595.0)
                    scale = min(pw / w, ph / h)
                    iw, ih = w * scale, h * scale
                    page = out.new_page(width=pw, height=ph)
                    rect = fitz.Rect((pw - iw) / 2, (ph - ih) / 2, (pw + iw) / 2, (ph + ih) / 2)
                else:
                    d = dpi if 50 <= dpi <= 1200 else 96.0
                    pw, ph = w * 72 / d, h * 72 / d
                    page = out.new_page(width=pw, height=ph)
                    rect = page.rect
                page.insert_image(rect, stream=data)
            ctx.progress((0.4 if searchable else 0.9) * (k + 1) / len(files))
        result = out
        if searchable:
            ctx.log(f"  running OCR ({s['lang']}) with {ctx.workers} thread(s)")
            with tempfile.TemporaryDirectory() as td:
                result, _ = searchable_doc(ctx, out, False, s["lang"], td,
                                           lambda k, t: ctx.progress(0.4 + 0.55 * k / t))
        with staged(final) as tmp:
            result.save(str(tmp), garbage=3, deflate=True)
        return [final]
    finally:
        if result is not None and result is not out:
            result.close()
        out.close()


def pdf_to_images(ctx: Ctx, src: Path):
    fmt = ctx.s["img_format"].upper()
    dpi = int(ctx.s["img_dpi"])
    ext = ".png" if fmt == "PNG" else ".jpg"
    doc = open_pdf(ctx, src)
    try:
        n = len(doc)
        folder = ctx.out_folder(src, "_images")
        folder.mkdir(parents=True, exist_ok=True)
        width = max(3, len(str(n)))
        ctx.log(f"  rendering {n} page(s) at {dpi} DPI to {fmt}")
        for i, page in enumerate(doc):
            ctx.check_cancel()
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            target = folder / f"{src.stem}_page_{i + 1:0{width}d}{ext}"
            if fmt == "PNG":
                pix.save(str(target))
            else:
                from PIL import Image

                Image.frombytes("RGB", (pix.width, pix.height), pix.samples).save(
                    str(target), "JPEG", quality=90, dpi=(dpi, dpi))
            ctx.progress((i + 1) / n)
        return [folder]
    finally:
        doc.close()


# ----------------------------------------------------------------------------
# PDF tools
# ----------------------------------------------------------------------------
def merge_pdfs(ctx: Ctx, files):
    if len(files) < 2:
        raise RuntimeError("Add at least two PDFs to merge.")
    name = re.sub(r'[\\/:*?"<>|]+', "_", (ctx.s["merge_name"] or "merged").strip()) or "merged"
    if name.lower().endswith(".pdf"):
        name = name[:-4]
    d = ctx.out_dir or files[0].parent
    final = d / f"{name}.pdf"
    if not ctx.overwrite:
        final = unique_path(final)
    out = fitz.open()
    try:
        for k, f in enumerate(files):
            ctx.check_cancel()
            ctx.log(f"  adding {f.name}")
            doc = open_pdf(ctx, f)
            try:
                note_protected(ctx, doc)
                out.insert_pdf(doc)
            finally:
                doc.close()
            ctx.progress((k + 1) / len(files))
        with staged(final) as tmp:
            out.save(str(tmp), garbage=3, deflate=True)
        ctx.log(f"  {len(out)} pages in total")
        return [final]
    finally:
        out.close()


def split_pdf(ctx: Ctx, src: Path):
    mode, spec = ctx.s["split_mode"], ctx.s["split_spec"].strip()
    doc = open_pdf(ctx, src)
    try:
        n = len(doc)
        note_protected(ctx, doc)
        if mode == "Every page":
            groups = [[i] for i in range(n)]
        elif mode == "Every N pages":
            size = int(spec)
            if size < 1:
                raise ValueError("N must be 1 or more")
            groups = [list(range(i, min(i + size, n))) for i in range(0, n, size)]
        else:
            groups = [sorted(set(g)) for g in parse_groups(spec, n)]
        if not groups:
            raise ValueError("nothing to split")
        folder = ctx.out_folder(src, "_split")
        folder.mkdir(parents=True, exist_ok=True)
        width = len(str(n))
        outputs = []
        for k, g in enumerate(groups):
            ctx.check_cancel()
            a, b = g[0] + 1, g[-1] + 1
            label = f"p{a:0{width}d}" if len(g) == 1 else f"p{a:0{width}d}-{b:0{width}d}"
            final = folder / f"{src.stem}_{label}.pdf"
            if not ctx.overwrite:
                final = unique_path(final)
            new = fitz.open()
            try:
                for p in g:
                    new.insert_pdf(doc, from_page=p, to_page=p)
                with staged(final) as tmp:
                    new.save(str(tmp), garbage=3, deflate=True)
            finally:
                new.close()
            outputs.append(final)
            ctx.progress((k + 1) / len(groups))
        ctx.log(f"  created {len(outputs)} file(s) in {folder.name}")
        return [folder]
    finally:
        doc.close()


def rotate_pdf(ctx: Ctx, src: Path):
    angle = {"90° clockwise": 90, "180°": 180, "90° counter-clockwise": 270}[ctx.s["rotate_angle"]]
    spec = ctx.s["rotate_pages"].strip()
    final = ctx.out_file(src, "_rotated", ".pdf")
    doc = open_pdf(ctx, src)
    try:
        n = len(doc)
        note_protected(ctx, doc)
        pages = parse_pages(spec, n) if spec else list(range(n))
        for p in pages:
            doc[p].set_rotation((doc[p].rotation + angle) % 360)
        ctx.log(f"  rotated {len(pages)} page(s)")
        with staged(final) as tmp:
            doc.save(str(tmp), garbage=3, deflate=True)
        ctx.progress(1)
        return [final]
    finally:
        doc.close()


def delete_pages(ctx: Ctx, src: Path):
    spec = ctx.s["pages_spec"].strip()
    final = ctx.out_file(src, "_edited", ".pdf")
    doc = open_pdf(ctx, src)
    try:
        n = len(doc)
        note_protected(ctx, doc)
        gone = set(parse_pages(spec, n))
        keep = [i for i in range(n) if i not in gone]
        if not keep:
            raise ValueError("that would delete every page")
        doc.select(keep)
        ctx.log(f"  removed {len(gone)} page(s), {len(keep)} remain")
        with staged(final) as tmp:
            doc.save(str(tmp), garbage=3, deflate=True)
        ctx.progress(1)
        return [final]
    finally:
        doc.close()


def reorder_pages(ctx: Ctx, src: Path):
    spec = ctx.s["pages_spec"].strip()
    final = ctx.out_file(src, "_reordered", ".pdf")
    doc = open_pdf(ctx, src)
    try:
        n = len(doc)
        note_protected(ctx, doc)
        order = parse_pages(spec, n, ordered=True)
        listed = set(order)
        order += [i for i in range(n) if i not in listed]  # pages you didn't list follow in original order
        doc.select(order)
        ctx.log(f"  new order: {', '.join(str(i + 1) for i in order[:30])}{' …' if len(order) > 30 else ''}")
        with staged(final) as tmp:
            doc.save(str(tmp), garbage=3, deflate=True)
        ctx.progress(1)
        return [final]
    finally:
        doc.close()


COMPRESS_PRESETS = {
    "Balanced": dict(dpi_threshold=170, dpi_target=130, quality=75),
    "Strong": dict(dpi_threshold=130, dpi_target=100, quality=50),
}


def compress_pdf(ctx: Ctx, src: Path):
    level = ctx.s["compress_level"]
    final = ctx.out_file(src, "_compressed", ".pdf")
    before = src.stat().st_size
    doc = open_pdf(ctx, src)
    try:
        note_protected(ctx, doc)
        key = level.split(" ")[0]
        if key in COMPRESS_PRESETS:
            if hasattr(doc, "rewrite_images"):
                ctx.progress(0.1)
                try:
                    doc.rewrite_images(**COMPRESS_PRESETS[key])
                except Exception as e:
                    ctx.log(f"  image recompression skipped ({e})")
            else:
                ctx.log("  this PyMuPDF version can't recompress images; doing lossless compression only")
        ctx.check_cancel()
        with staged(final) as tmp:
            doc.save(str(tmp), garbage=4, deflate=True, clean=True)
        ctx.progress(1)
    finally:
        doc.close()
    after = final.stat().st_size
    change = (after - before) / before * 100 if before else 0
    ctx.log(f"  {human_size(before)} → {human_size(after)} ({change:+.0f}%)"
            + ("  (no reduction: already well compressed)" if after >= before else ""))
    return [final]


def unlock_pdf(ctx: Ctx, src: Path):
    final = ctx.out_file(src, "_unlocked", ".pdf")
    doc = open_pdf(ctx, src)
    try:
        if not is_protected(doc):
            ctx.log("  skipped: this PDF has no password or restrictions")
            return []
        with staged(final) as tmp:
            doc.save(str(tmp), encryption=fitz.PDF_ENCRYPT_NONE, garbage=3, deflate=True)
        ctx.progress(1)
        return [final]
    finally:
        doc.close()


# ----------------------------------------------------------------------------
# Task routing
# ----------------------------------------------------------------------------
def route_auto(ctx: Ctx, src: Path):
    ext = src.suffix.lower()
    if ext in OFFICE_EXT:
        return office_to_pdf(ctx, src)
    if ext in IMAGE_EXT:
        return images_to_pdf(ctx, [src])
    if ext in PDF_EXT:
        return pdf_to_searchable(ctx, src) if ctx.s["auto_pdf"].startswith("Searchable") else pdf_to_word(ctx, src)
    raise RuntimeError("unsupported file type")


SINGLE_TASKS = {
    "auto": route_auto,
    "office": office_to_pdf,
    "pdf2word": pdf_to_word,
    "searchable": pdf_to_searchable,
    "pdf2img": pdf_to_images,
    "split": split_pdf,
    "rotate": rotate_pdf,
    "delete": delete_pages,
    "reorder": reorder_pages,
    "compress": compress_pdf,
    "unlock": unlock_pdf,
}
GROUP_TASKS = {"merge": merge_pdfs, "img2pdf": images_to_pdf}


def make_units(task: str, files: list, combine_images: bool) -> list:
    """Split the file list into units of work: one per file, or one group (merge / combined images)."""
    if task == "merge" or (task == "img2pdf" and combine_images):
        return [list(files)]
    return [[f] for f in files]


def run_unit(ctx: Ctx, task: str, unit: list):
    if task in GROUP_TASKS:
        return GROUP_TASKS[task](ctx, unit)
    return SINGLE_TASKS[task](ctx, unit[0])


def run_batch(settings: dict, log, progress, cancel, ask_password) -> dict:
    """Run every unit of work. Returns a summary dict. (Called on a worker thread.)"""
    task = settings["task"]
    units = make_units(task, settings["files"], settings["img_combine"])
    ctx = Ctx(settings, log, progress, cancel, ask_password)
    ctx.total = len(units)
    ok = failed = 0
    ok_files, failed_files, outputs = [], [], []
    cancelled = False
    try:
        for idx, unit in enumerate(units):
            if cancel.is_set():
                cancelled = True
                break
            ctx.base = idx
            label = unit[0].name if len(unit) == 1 else f"{len(unit)} files"
            log(f"[{idx + 1}/{len(units)}] {label}")
            try:
                outs = run_unit(ctx, task, unit)
                for o in outs:
                    log(f"  ✓ saved: {o}")
                ok += 1
                ok_files += unit
                outputs += outs
            except Cancelled:
                log("  cancelled")
                cancelled = True
                break
            except PasswordSkipped as e:
                failed += 1
                failed_files += unit
                log(f"  ✗ skipped: {e}")
            except Exception as e:  # keep going with the remaining files
                failed += 1
                failed_files += unit
                log(f"  ✗ failed: {e}")
                log(traceback.format_exc(limit=1).strip())
            progress((idx + 1) / len(units))
    finally:
        ctx.close()  # always close Word/Excel/PowerPoint
    handled = set(ok_files) | set(failed_files)
    remaining = [f for f in settings["files"] if f not in handled]
    return dict(ok=ok, failed=failed, ok_files=ok_files, failed_files=failed_files,
                remaining=remaining if cancelled else [], outputs=outputs, cancelled=cancelled)


# ----------------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------------
class PasswordDialog(ctk.CTkToplevel):
    """Modal password prompt (the text is masked)."""

    def __init__(self, parent, name: str, attempt: int):
        super().__init__(parent)
        self.result = None
        self.title("Password required")
        self.resizable(False, False)
        self.transient(parent)
        self.grid_columnconfigure(0, weight=1)

        msg = f"“{name}” is password-protected."
        ctk.CTkLabel(self, text=msg, wraplength=340, justify="left").grid(row=0, column=0, padx=20, pady=(18, 4), sticky="w")
        if attempt > 0:
            ctk.CTkLabel(self, text="That password was incorrect. Try again.", text_color=("#b42318", "#f97066")).grid(
                row=1, column=0, padx=20, sticky="w")
        self.entry = ctk.CTkEntry(self, show="•", width=340)
        self.entry.grid(row=2, column=0, padx=20, pady=10)
        row = ctk.CTkFrame(self, fg_color="transparent")
        row.grid(row=3, column=0, padx=20, pady=(0, 18), sticky="e")
        ctk.CTkButton(row, text="Skip file", width=90, fg_color="transparent", border_width=1,
                      text_color=("gray10", "gray90"), command=self._skip).pack(side="left", padx=(0, 8))
        ctk.CTkButton(row, text="OK", width=90, command=self._ok).pack(side="left")

        self.bind("<Return>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self._skip())
        self.protocol("WM_DELETE_WINDOW", self._skip)
        self.update_idletasks()
        x = parent.winfo_rootx() + (parent.winfo_width() - 380) // 2
        y = parent.winfo_rooty() + 120
        self.geometry(f"380x{self.winfo_reqheight()}+{max(x, 0)}+{max(y, 0)}")
        self.after(150, self._focus)

    def _focus(self):
        try:
            self.grab_set()
            self.entry.focus_set()
        except Exception:
            pass

    def _ok(self):
        self.result = self.entry.get()
        self.destroy()

    def _skip(self):
        self.result = None
        self.destroy()


_APP_BASES = (ctk.CTk, TkinterDnD.DnDWrapper) if HAS_DND else (ctk.CTk,)


class App(*_APP_BASES):
    def __init__(self):
        super().__init__()
        if HAS_DND:
            self.TkdndVersion = TkinterDnD._require(self)
        self.title("Doc ⇄ PDF Converter (OCR)")
        w, h = 860, 720  # opening size
        x = (self.winfo_screenwidth() - w) // 2
        y = max((self.winfo_screenheight() - h) // 2 - 20, 0)
        self.geometry(f"{w}x{h}+{x}+{y}")  # open centred on screen
        self.minsize(780, 620)
        ctk.set_appearance_mode("system")
        ctk.set_default_color_theme("blue")

        self.cfg = load_settings()
        self.files: list[Path] = []
        self.status: dict[Path, str] = {}  # "ok" / "fail" marks shown in the list
        self.retry_files: list[Path] = []
        self.msgs: queue.Queue = queue.Queue()
        self.pw_reply: queue.Queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.busy = False
        self.closing = False

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._poll_queue)
        self.after(700, self._check_tesseract)

    # ---- helpers ----------------------------------------------------------------
    def _cfg(self, key, default):
        v = self.cfg.get(key, default)
        return v if isinstance(v, type(default)) else default

    def _task_key(self) -> str:
        return TASK_BY_LABEL[self.task_var.get()][1]

    def _current_ext(self):
        return TASK_BY_LABEL[self.task_var.get()][2]

    def _menu(self, parent, values, var, width=130, command=None):
        return ctk.CTkOptionMenu(parent, values=values, variable=var, width=width, command=command)

    def _hint(self, parent, text):
        return ctk.CTkLabel(parent, text=text, text_color="gray50", anchor="w", justify="left")

    # ---- UI construction --------------------------------------------------------
    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)
        self.grid_rowconfigure(5, weight=1)

        # Row 0: title + task
        top = ctk.CTkFrame(self, fg_color="transparent")
        top.grid(row=0, column=0, padx=20, pady=(16, 6), sticky="ew")
        top.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(top, text="Doc ⇄ PDF Converter", font=ctk.CTkFont(size=22, weight="bold")).grid(
            row=0, column=0, sticky="w")
        ctk.CTkLabel(top, text="Task:").grid(row=0, column=1, padx=(0, 8))
        saved = self._cfg("task", TASKS[0][0])
        self.task_var = ctk.StringVar(value=saved if saved in TASK_BY_LABEL else TASKS[0][0])
        self.task_menu = ctk.CTkOptionMenu(top, values=TASK_LABELS, variable=self.task_var, width=300,
                                           command=self._on_task_change)
        self.task_menu.grid(row=0, column=2)

        # Row 1: file buttons
        btns = ctk.CTkFrame(self, fg_color="transparent")
        btns.grid(row=1, column=0, padx=20, pady=4, sticky="ew")
        ctk.CTkButton(btns, text="Add files…", width=105, command=self.add_files).pack(side="left")
        ctk.CTkButton(btns, text="Add folder…", width=105, command=self.add_folder).pack(side="left", padx=8)
        ctk.CTkButton(btns, text="Sort A→Z", width=85, fg_color="transparent", border_width=1,
                      text_color=("gray10", "gray90"), command=self.sort_files).pack(side="left")
        ctk.CTkButton(btns, text="Clear", width=70, fg_color="transparent", border_width=1,
                      text_color=("gray10", "gray90"), command=self.clear_files).pack(side="left", padx=8)
        self.count_label = ctk.CTkLabel(btns, text="0 files")
        self.count_label.pack(side="right")

        # Row 2: file list
        self.list_frame = ctk.CTkScrollableFrame(self, label_text="Files")
        self.list_frame.grid(row=2, column=0, padx=20, pady=4, sticky="nsew")
        self.list_frame.grid_columnconfigure(0, weight=1)

        # Row 3: options
        opts = ctk.CTkFrame(self)
        opts.grid(row=3, column=0, padx=20, pady=6, sticky="ew")
        opts.grid_columnconfigure(0, weight=1)
        self._build_ocr_row(opts)
        self._build_task_groups(opts)
        self._build_common_row(opts)

        # Row 4: output folder
        out = ctk.CTkFrame(self, fg_color="transparent")
        out.grid(row=4, column=0, padx=20, pady=4, sticky="ew")
        out.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(out, text="Save to:").grid(row=0, column=0, padx=(0, 8))
        self.out_entry = ctk.CTkEntry(out, placeholder_text="Same folder as each source file")
        self.out_entry.grid(row=0, column=1, sticky="ew")
        saved_out = self._cfg("out_dir", "")
        if saved_out and Path(saved_out).is_dir():
            self.out_entry.insert(0, saved_out)
        ctk.CTkButton(out, text="Browse…", width=90, command=self.choose_output).grid(row=0, column=2, padx=(8, 0))

        # Row 5: log
        self.log_box = ctk.CTkTextbox(self, height=90, state="disabled")
        self.log_box.grid(row=5, column=0, padx=20, pady=6, sticky="nsew")

        # Row 6: actions + progress
        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.grid(row=6, column=0, padx=20, pady=(2, 16), sticky="ew")
        bottom.grid_columnconfigure(4, weight=1)
        self.convert_btn = ctk.CTkButton(bottom, text="Convert", width=120, height=36,
                                         font=ctk.CTkFont(size=15, weight="bold"), command=self.start_conversion)
        self.convert_btn.grid(row=0, column=0)
        self.cancel_btn = ctk.CTkButton(bottom, text="Cancel", width=80, height=36, state="disabled",
                                        fg_color=("#b42318", "#912018"), hover_color=("#912018", "#7a1b13"),
                                        command=self.cancel_conversion)
        self.cancel_btn.grid(row=0, column=1, padx=(8, 0))
        self.retry_btn = ctk.CTkButton(bottom, text="Retry failed", width=100, height=36, state="disabled",
                                       fg_color="transparent", border_width=1, text_color=("gray10", "gray90"),
                                       command=self.retry_failed)
        self.retry_btn.grid(row=0, column=2, padx=8)
        ctk.CTkButton(bottom, text="Save log…", width=90, height=36, fg_color="transparent", border_width=1,
                      text_color=("gray10", "gray90"), command=self.save_log).grid(row=0, column=3)
        self.progress = ctk.CTkProgressBar(bottom)
        self.progress.set(0)
        self.progress.grid(row=0, column=4, padx=(16, 0), sticky="ew")

        if HAS_DND:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self._on_drop)

        self._on_task_change(self.task_var.get(), keep_files=True)

    def _build_ocr_row(self, opts):
        self.ocr_row = ctk.CTkFrame(opts, fg_color="transparent")
        self.ocr_row.grid(row=0, column=0, padx=10, pady=(10, 2), sticky="ew")
        self.ocr_var = ctk.StringVar(value=self._cfg("ocr_mode", "Auto"))
        self.lang_var = ctk.StringVar(value=self._cfg("lang", "eng"))
        self.threads_var = ctk.StringVar(value=self._cfg("threads", "Auto"))
        self.keep_var = ctk.BooleanVar(value=self._cfg("keep_breaks", False))

        self.ocr_lbl = ctk.CTkLabel(self.ocr_row, text="OCR:")
        self.ocr_menu = self._menu(self.ocr_row, ["Auto", "Force OCR", "Off"], self.ocr_var, 110)
        self.lang_lbl = ctk.CTkLabel(self.ocr_row, text="Language:")
        self.lang_box = ctk.CTkComboBox(self.ocr_row, values=["eng", "eng+hin", "eng+mal", "hin", "mal"],
                                        variable=self.lang_var, width=120)
        self.thr_lbl = ctk.CTkLabel(self.ocr_row, text="Threads:")
        self.thr_menu = self._menu(self.ocr_row, ["Auto", "1", "2", "3", "4", "6", "8"], self.threads_var, 75)
        self.keep_sw = ctk.CTkSwitch(self.ocr_row, text="Keep line breaks", variable=self.keep_var)
        widgets = [self.ocr_lbl, self.ocr_menu, self.lang_lbl, self.lang_box, self.thr_lbl, self.thr_menu, self.keep_sw]
        for col, w in enumerate(widgets):
            w.grid(row=0, column=col, padx=(12, 0) if w is self.keep_sw else (0, 6))

    def _build_task_groups(self, opts):
        self.task_holder = ctk.CTkFrame(opts, fg_color="transparent")
        self.task_holder.grid(row=1, column=0, padx=10, pady=2, sticky="ew")
        self.task_holder.grid_columnconfigure(0, weight=1)
        self.groups: dict[str, ctk.CTkFrame] = {}

        def group(name):
            f = ctk.CTkFrame(self.task_holder, fg_color="transparent")
            f.grid(row=0, column=0, sticky="ew")
            self.groups[name] = f
            return f

        # auto
        g = group("auto")
        self.auto_pdf_var = ctk.StringVar(value=self._cfg("auto_pdf", "Word (.docx)"))
        ctk.CTkLabel(g, text="PDFs become:").pack(side="left")
        self._menu(g, ["Word (.docx)", "Searchable PDF"], self.auto_pdf_var, 140).pack(side="left", padx=6)
        self._hint(g, "Office files and images always become PDFs.").pack(side="left", padx=8)

        # images -> pdf
        g = group("img2pdf")
        self.img_page_var = ctk.StringVar(value=self._cfg("img_page", "A4 (fit)"))
        self.img_combine_var = ctk.BooleanVar(value=self._cfg("img_combine", True))
        self.img_search_var = ctk.BooleanVar(value=self._cfg("img_searchable", False))
        ctk.CTkLabel(g, text="Page size:").pack(side="left")
        self._menu(g, ["A4 (fit)", "Original size"], self.img_page_var, 120).pack(side="left", padx=6)
        ctk.CTkSwitch(g, text="Combine into one PDF", variable=self.img_combine_var).pack(side="left", padx=10)
        ctk.CTkSwitch(g, text="Make searchable (OCR)", variable=self.img_search_var).pack(side="left", padx=4)

        # pdf -> images
        g = group("pdf2img")
        self.img_fmt_var = ctk.StringVar(value=self._cfg("img_format", "PNG"))
        self.img_dpi_var = ctk.StringVar(value=self._cfg("img_dpi", "200"))
        ctk.CTkLabel(g, text="Format:").pack(side="left")
        self._menu(g, ["PNG", "JPG"], self.img_fmt_var, 80).pack(side="left", padx=6)
        ctk.CTkLabel(g, text="Resolution (DPI):").pack(side="left", padx=(12, 0))
        self._menu(g, ["100", "150", "200", "300"], self.img_dpi_var, 80).pack(side="left", padx=6)
        self._hint(g, "Each PDF gets its own folder of page images.").pack(side="left", padx=8)

        # split
        g = group("split")
        self.split_mode_var = ctk.StringVar(value=self._cfg("split_mode", "Every page"))
        ctk.CTkLabel(g, text="Split:").pack(side="left")
        self._menu(g, ["Every page", "Every N pages", "Custom ranges"], self.split_mode_var, 140,
                   command=lambda _v: self._update_split_hint()).pack(side="left", padx=6)
        self.split_entry = ctk.CTkEntry(g, width=230)
        self.split_entry.pack(side="left", padx=6)
        self._hint(g, "Each part becomes its own PDF.").pack(side="left", padx=6)

        # rotate
        g = group("rotate")
        self.rot_var = ctk.StringVar(value=self._cfg("rotate_angle", "90° clockwise"))
        ctk.CTkLabel(g, text="Rotate:").pack(side="left")
        self._menu(g, ["90° clockwise", "180°", "90° counter-clockwise"], self.rot_var, 170).pack(side="left", padx=6)
        ctk.CTkLabel(g, text="Pages:").pack(side="left", padx=(12, 0))
        self.rot_entry = ctk.CTkEntry(g, width=230, placeholder_text="blank = all pages, or e.g. 1-3, 7")
        self.rot_entry.pack(side="left", padx=6)

        # delete / reorder
        g = group("pages")
        self.pages_lbl = ctk.CTkLabel(g, text="Pages:")
        self.pages_lbl.pack(side="left")
        self.pages_entry = ctk.CTkEntry(g, width=300)
        self.pages_entry.pack(side="left", padx=6)
        self.pages_hint = self._hint(g, "")
        self.pages_hint.pack(side="left", padx=6)

        # compress
        g = group("compress")
        self.comp_var = ctk.StringVar(value=self._cfg("compress_level", "Balanced"))
        ctk.CTkLabel(g, text="Level:").pack(side="left")
        self._menu(g, ["Light (lossless)", "Balanced", "Strong"], self.comp_var, 150).pack(side="left", padx=6)
        self._hint(g, "Balanced and Strong lower the resolution and quality of images.").pack(side="left", padx=8)

        # merge
        g = group("merge")
        ctk.CTkLabel(g, text="Merged file name:").pack(side="left")
        self.merge_entry = ctk.CTkEntry(g, width=200)
        self.merge_entry.insert(0, self._cfg("merge_name", "merged"))
        self.merge_entry.pack(side="left", padx=6)
        self._hint(g, ".pdf  ·  files are merged in list order (use ▲ ▼ to reorder)").pack(side="left", padx=6)

        # unlock
        g = group("unlock")
        self._hint(g, "Asks for the password when a PDF needs one. It can't recover forgotten passwords.").pack(side="left")

    def _build_common_row(self, opts):
        row = ctk.CTkFrame(opts, fg_color="transparent")
        row.grid(row=2, column=0, padx=10, pady=(2, 10), sticky="ew")
        self.exists_var = ctk.StringVar(value=self._cfg("overwrite", "Auto-rename"))
        self.open_var = ctk.BooleanVar(value=self._cfg("open_folder", True))
        ctk.CTkLabel(row, text="If a file exists:").pack(side="left")
        self._menu(row, ["Auto-rename", "Overwrite"], self.exists_var, 120).pack(side="left", padx=6)
        ctk.CTkCheckBox(row, text="Open folder when finished", variable=self.open_var).pack(side="left", padx=20)

    # ---- task switching -----------------------------------------------------------
    def _on_task_change(self, _label=None, keep_files=False):
        key = self._task_key()
        ext = self._current_ext()
        if not keep_files:
            self.files = [f for f in self.files if f.suffix.lower() in ext]  # keep files that still fit
            self.status.clear()
            self.retry_files = []
            self.retry_btn.configure(state="disabled", text="Retry failed")
        self._refresh_list()

        # OCR row
        ocr_visible = key in OCR_TASKS
        if ocr_visible:
            self.ocr_row.grid()
        else:
            self.ocr_row.grid_remove()
        show_mode = key in ("auto", "pdf2word", "searchable")
        for w in (self.ocr_lbl, self.ocr_menu):
            w.grid() if show_mode else w.grid_remove()
        self.keep_sw.grid() if key in ("auto", "pdf2word") else self.keep_sw.grid_remove()
        values = ["Auto", "Force OCR"] if key == "searchable" else ["Auto", "Force OCR", "Off"]
        self.ocr_menu.configure(values=values)
        if self.ocr_var.get() not in values:
            self.ocr_var.set("Auto")

        # task-specific group
        group_of = {"auto": "auto", "img2pdf": "img2pdf", "pdf2img": "pdf2img", "split": "split",
                    "rotate": "rotate", "delete": "pages", "reorder": "pages", "merge": "merge",
                    "compress": "compress", "unlock": "unlock"}
        name = group_of.get(key)
        for gname, frame in self.groups.items():
            frame.grid() if gname == name else frame.grid_remove()
        if name:
            self.task_holder.grid()
        else:
            self.task_holder.grid_remove()

        if key == "delete":
            self.pages_lbl.configure(text="Pages to delete:")
            self.pages_entry.configure(placeholder_text="e.g. 2, 5-7, last")
            self.pages_hint.configure(text="")
        elif key == "reorder":
            self.pages_lbl.configure(text="New order:")
            self.pages_entry.configure(placeholder_text="e.g. 3, 1, 2, 5-9")
            self.pages_hint.configure(text="Pages you don't list follow at the end. 9-5 counts down.")
        self._update_split_hint()

    def _update_split_hint(self):
        mode = self.split_mode_var.get()
        text = {"Every page": "(not needed)", "Every N pages": "N, e.g. 10",
                "Custom ranges": "e.g. 1-3, 4-6, 7"}[mode]
        self.split_entry.configure(placeholder_text=text, state="disabled" if mode == "Every page" else "normal")

    # ---- file handling ---------------------------------------------------------------
    def add_files(self):
        key = self._task_key()
        ext = self._current_ext()
        label = TASK_BY_KEY[key][3]
        pattern = " ".join(f"*{e}" for e in ext)
        paths = filedialog.askopenfilenames(title="Select files", filetypes=[(label, pattern), ("All files", "*.*")])
        self._add_paths(Path(p) for p in paths)

    def add_folder(self):
        folder = filedialog.askdirectory(title="Select a folder")
        if folder:
            ext = self._current_ext()
            self._add_paths(sorted(p for p in Path(folder).iterdir() if p.suffix.lower() in ext))

    def _on_drop(self, event):
        if self.busy:
            return
        ext = self._current_ext()
        found, ignored = [], []
        for raw in self.tk.splitlist(event.data):  # handles paths with spaces
            p = Path(raw)
            if p.is_dir():
                found.extend(sorted(q for q in p.iterdir() if q.suffix.lower() in ext))
            elif p.suffix.lower() in ext:
                found.append(p)
            else:
                ignored.append(p.name)
        if ignored:
            self.log(f"Ignored (not supported for this task): {', '.join(ignored)}")
        self._add_paths(found)

    def _add_paths(self, paths):
        ext = self._current_ext()
        for p in paths:
            if p.suffix.lower() in ext and p not in self.files and not p.name.startswith("~$"):
                self.files.append(p)
        self._refresh_list()

    def remove_file(self, path: Path):
        if not self.busy and path in self.files:
            self.files.remove(path)
            self.status.pop(path, None)
            self._refresh_list()

    def move_file(self, path: Path, delta: int):
        if self.busy or path not in self.files:
            return
        i = self.files.index(path)
        j = i + delta
        if 0 <= j < len(self.files):
            self.files[i], self.files[j] = self.files[j], self.files[i]
            self._refresh_list()

    def sort_files(self):
        if not self.busy:
            self.files.sort(key=lambda p: (p.parent.as_posix().lower(), p.name.lower()))
            self._refresh_list()

    def clear_files(self):
        if self.busy:
            return
        self.files.clear()
        self.status.clear()
        self._refresh_list()

    def _refresh_list(self):
        for child in self.list_frame.winfo_children():
            child.destroy()
        if not self.files:
            hint = ("Drag & drop files or folders here, or use the buttons above"
                    if HAS_DND else "Use the buttons above to add files\n(optional: pip install tkinterdnd2 for drag & drop)")
            ctk.CTkLabel(self.list_frame, text=hint, text_color="gray50", pady=24).grid(sticky="ew")
        flat = dict(fg_color="transparent", text_color=("gray20", "gray80"), hover_color=("gray80", "gray30"),
                    width=26, height=24)
        for p in self.files:
            row = ctk.CTkFrame(self.list_frame, fg_color="transparent")
            row.grid(sticky="ew", pady=1)
            row.grid_columnconfigure(0, weight=1)
            mark = {"ok": "✓  ", "fail": "✗  "}.get(self.status.get(p), "")
            color = {"ok": ("#1a7f37", "#3fb950"), "fail": ("#b42318", "#f97066")}.get(self.status.get(p))
            lbl = ctk.CTkLabel(row, text=f"{mark}{p}", anchor="w")
            if color:
                lbl.configure(text_color=color)
            lbl.grid(row=0, column=0, sticky="ew")
            ctk.CTkButton(row, text="▲", command=lambda x=p: self.move_file(x, -1), **flat).grid(row=0, column=1)
            ctk.CTkButton(row, text="▼", command=lambda x=p: self.move_file(x, 1), **flat).grid(row=0, column=2)
            ctk.CTkButton(row, text="✕", command=lambda x=p: self.remove_file(x), **flat).grid(row=0, column=3)
        n = len(self.files)
        self.count_label.configure(text=f"{n} file{'s' if n != 1 else ''}")

    def choose_output(self):
        folder = filedialog.askdirectory(title="Choose output folder")
        if folder:
            self.out_entry.delete(0, "end")
            self.out_entry.insert(0, folder)

    # ---- logging / queue --------------------------------------------------------------
    def log(self, text: str):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", text + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def save_log(self):
        content = self.log_box.get("1.0", "end").strip()
        if not content:
            messagebox.showinfo("Save log", "The log is empty.")
            return
        path = filedialog.asksaveasfilename(
            title="Save log", defaultextension=".txt", filetypes=[("Text file", "*.txt")],
            initialfile=f"converter-log-{time.strftime('%Y%m%d-%H%M%S')}.txt")
        if path:
            try:
                Path(path).write_text(content + "\n", encoding="utf-8")
            except OSError as e:
                messagebox.showerror("Save log", f"Could not save the log:\n{e}")

    def _poll_queue(self):
        try:
            while True:
                kind, value = self.msgs.get_nowait()
                if kind == "log":
                    self.log(value)
                elif kind == "progress":
                    self.progress.set(value)
                elif kind == "ask_password":
                    self._show_password_dialog(*value)
                elif kind == "done":
                    self._finish(value)
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)

    def _check_tesseract(self):
        """Warn once at startup if Tesseract isn't installed, and offer to open the download page."""
        try:
            ok = configure_tesseract()
        except Exception:
            ok = False
        if ok:
            return
        self.log("Tesseract OCR not found: OCR features are unavailable until it is installed.")
        if messagebox.askyesno(
            "Tesseract OCR not found",
            TESSERACT_MISSING_MSG + "\n\nOpen the download page now?",
            icon="warning",
        ):
            webbrowser.open(TESSERACT_DOWNLOAD_URL)

    def _show_password_dialog(self, name, attempt):
        dlg = PasswordDialog(self, name, attempt)
        self.wait_window(dlg)
        self.pw_reply.put(dlg.result)

    def _ask_password(self, name, attempt):
        """Called on the worker thread: asks the UI thread and waits for the answer."""
        self.msgs.put(("ask_password", (name, attempt)))
        while True:
            try:
                return self.pw_reply.get(timeout=0.2)
            except queue.Empty:
                if self.cancel_event.is_set():
                    return None

    # ---- settings ------------------------------------------------------------------------
    def _collect(self) -> dict:
        out = self.out_entry.get().strip()
        return dict(
            task=self._task_key(),
            files=list(self.files),
            out_dir=Path(out) if out else None,
            overwrite=self.exists_var.get() == "Overwrite",
            ocr_mode=self.ocr_var.get(),
            lang=self.lang_var.get().strip() or "eng",
            threads=self.threads_var.get(),
            keep_breaks=bool(self.keep_var.get()),
            auto_pdf=self.auto_pdf_var.get(),
            img_page=self.img_page_var.get(),
            img_combine=bool(self.img_combine_var.get()),
            img_searchable=bool(self.img_search_var.get()),
            img_format=self.img_fmt_var.get(),
            img_dpi=self.img_dpi_var.get(),
            split_mode=self.split_mode_var.get(),
            split_spec=self.split_entry.get(),
            rotate_angle=self.rot_var.get(),
            rotate_pages=self.rot_entry.get(),
            pages_spec=self.pages_entry.get(),
            compress_level=self.comp_var.get(),
            merge_name=self.merge_entry.get().strip() or "merged",
        )

    def _save_settings(self):
        s = self._collect()
        keep = ("ocr_mode", "lang", "threads", "keep_breaks", "auto_pdf", "img_page", "img_combine",
                "img_searchable", "img_format", "img_dpi", "split_mode", "rotate_angle", "compress_level",
                "merge_name")
        data = {k: s[k] for k in keep}
        data["task"] = self.task_var.get()
        data["out_dir"] = str(s["out_dir"]) if s["out_dir"] else ""
        data["overwrite"] = self.exists_var.get()
        data["open_folder"] = bool(self.open_var.get())
        save_settings(data)

    # ---- running ---------------------------------------------------------------------------
    def _validate(self, s: dict):
        task = s["task"]
        if s["out_dir"] and not s["out_dir"].is_dir():
            return "That output folder does not exist."
        if task == "merge" and len(s["files"]) < 2:
            return "Add at least two PDFs to merge."
        try:
            if task in ("delete", "reorder"):
                check_spec_syntax(s["pages_spec"])
            elif task == "rotate" and s["rotate_pages"].strip():
                check_spec_syntax(s["rotate_pages"])
            elif task == "split":
                if s["split_mode"] == "Every N pages":
                    if not s["split_spec"].strip().isdigit() or int(s["split_spec"]) < 1:
                        return "For 'Every N pages', enter a whole number such as 10."
                elif s["split_mode"] == "Custom ranges":
                    check_spec_syntax(s["split_spec"])
        except ValueError as e:
            return f"Page list problem: {e}"
        return None

    def start_conversion(self, files=None):
        if self.busy:
            return
        s = self._collect()
        if files is not None:
            s["files"] = list(files)
        if not s["files"]:
            messagebox.showinfo("Nothing to do", "Add at least one file first.")
            return
        problem = self._validate(s)
        if problem:
            messagebox.showerror("Check your settings", problem)
            return

        self._save_settings()
        self.busy = True
        self.cancel_event.clear()
        self.status = {k: v for k, v in self.status.items() if k not in s["files"]}
        self._refresh_list()
        self.convert_btn.configure(state="disabled", text="Working…")
        self.cancel_btn.configure(state="normal", text="Cancel")
        self.retry_btn.configure(state="disabled")
        self.progress.set(0)
        threading.Thread(target=self._worker, args=(s,), daemon=True).start()

    def _worker(self, s):
        post = self.msgs.put
        try:
            summary = run_batch(s, lambda t: post(("log", t)), lambda f: post(("progress", f)),
                                self.cancel_event, self._ask_password)
        except Exception as e:  # something unexpected outside a single file
            post(("log", f"✗ {e}"))
            post(("log", traceback.format_exc(limit=2).strip()))
            summary = dict(ok=0, failed=len(s["files"]), ok_files=[], failed_files=list(s["files"]),
                           remaining=[], outputs=[], cancelled=False)
        post(("log", f"\nDone. {summary['ok']} succeeded, {summary['failed']} failed"
                     + (", cancelled." if summary["cancelled"] else ".")))
        post(("done", summary))

    def cancel_conversion(self):
        if self.busy:
            self.cancel_event.set()
            self.cancel_btn.configure(state="disabled", text="Cancelling…")
            self.log("Cancelling after the current step…")

    def retry_failed(self):
        if self.retry_files and not self.busy:
            self.start_conversion(files=list(self.retry_files))

    def _finish(self, r):
        self.busy = False
        self.convert_btn.configure(state="normal", text="Convert")
        self.cancel_btn.configure(state="disabled", text="Cancel")
        for f in r["ok_files"]:
            self.status[f] = "ok"
        for f in r["failed_files"]:
            self.status[f] = "fail"
        self._refresh_list()

        self.retry_files = list(r["failed_files"]) + list(r["remaining"])
        n = len(self.retry_files)
        self.retry_btn.configure(state="normal" if n else "disabled",
                                 text=f"Retry ({n})" if n else "Retry failed")
        self._save_settings()

        if self.closing:
            self.destroy()
            return
        if self.open_var.get() and r["outputs"] and not r["cancelled"]:
            first = r["outputs"][0]
            target = self.out_entry.get().strip() or (first if first.is_dir() else first.parent)
            open_folder(Path(target))

        ok, failed = r["ok"], r["failed"]
        if r["cancelled"]:
            messagebox.showinfo("Cancelled", f"Stopped. {ok} finished, {failed} failed, {len(r['remaining'])} not started.")
        elif failed:
            messagebox.showwarning("Finished with errors", f"{ok} succeeded, {failed} failed. See the log; use Retry to try the failed ones again.")
        else:
            messagebox.showinfo("Finished", f"All {ok} item(s) done.")

    def _on_close(self):
        if self.busy:
            if messagebox.askyesno("Quit", "A conversion is running. Cancel it and quit?"):
                self.closing = True
                self.cancel_event.set()
                self.cancel_btn.configure(state="disabled", text="Cancelling…")
            return
        self._save_settings()
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
