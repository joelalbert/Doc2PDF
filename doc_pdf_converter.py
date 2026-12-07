"""
Doc <-> PDF Converter (with OCR)
--------------------------------
Batch tool with three modes (drag and drop files or folders onto the window):
    1. Word (.doc/.docx) -> PDF
    2. PDF -> Word (.docx), with OCR for scanned pages
    3. Scanned PDF -> Searchable PDF (adds an invisible, selectable text layer)
GUI built with customtkinter.

Python packages:
    pip install customtkinter pymupdf python-docx pytesseract pillow pywin32 tkinterdnd2
    pip install pdf2docx      # OPTIONAL: "full" build. Leave it out for the small "lite" build.
    (tkinterdnd2 is optional: without it the app works, just without drag and drop)
    (pdf2docx is optional: without it, digital PDFs are converted with a simpler built-in
     converter that keeps text, bold/italic and images but not tables or column layout)

External programs:
    * Tesseract OCR   (needed for OCR; install extra language packs for Hindi/Malayalam etc.)
        Windows: https://github.com/UB-Mannheim/tesseract/wiki
        macOS:   brew install tesseract tesseract-lang
        Linux:   sudo apt install tesseract-ocr tesseract-ocr-hin tesseract-ocr-mal
    * Microsoft Word  (Windows only; used for Word -> PDF, handles .doc and .docx)
"""

import os
import queue
import re
import shutil
import sys
import tempfile
import threading
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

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

# A --windowed PyInstaller build has no console, so stdout/stderr are None and any
# library that prints or logs would crash with "'NoneType' object has no attribute 'write'".
for _name in ("stdout", "stderr"):
    if getattr(sys, _name) is None:
        setattr(sys, _name, open(os.devnull, "w"))

WORD_EXT = (".doc", ".docx")
PDF_EXT = (".pdf",)
MODE_W2P = "Word  →  PDF"
MODE_P2W = "PDF  →  Word"
MODE_SRCH = "Scanned PDF  →  Searchable PDF"
OCR_DPI = 300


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


def configure_tesseract() -> bool:
    """Point pytesseract at the Tesseract binary if it isn't on PATH."""
    import pytesseract

    # 1) Tesseract bundled inside a PyInstaller build (folder "tesseract" next to the app data)
    base = getattr(sys, "_MEIPASS", None)
    if base:
        exe = Path(base, "tesseract", "tesseract.exe")
        if exe.exists():
            os.environ["TESSDATA_PREFIX"] = str(Path(base, "tesseract", "tessdata"))
            pytesseract.pytesseract.tesseract_cmd = str(exe)
            return True

    # 2) Installed system-wide
    if shutil.which("tesseract"):
        return True
    for p in (
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        "/opt/homebrew/bin/tesseract",
        "/usr/local/bin/tesseract",
    ):
        if os.path.exists(p):
            pytesseract.pytesseract.tesseract_cmd = p
            return True
    return False


_CONTROL_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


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
# Conversion back-ends
# ----------------------------------------------------------------------------
class WordApp:
    """
    Drives Microsoft Word through COM (Windows only). Word is started once and reused for
    the whole batch. Handles both .doc and .docx.
    """

    def __enter__(self):
        if sys.platform != "win32":
            raise RuntimeError("Word → PDF needs Microsoft Word, which is only available on Windows here.")
        try:
            import pythoncom
            import win32com.client
        except ImportError as e:
            raise RuntimeError("The pywin32 package is missing. Run: pip install pywin32") from e
        pythoncom.CoInitialize()  # required because conversion runs in a worker thread
        try:
            self.app = win32com.client.DispatchEx("Word.Application")  # separate instance
        except Exception as e:
            pythoncom.CoUninitialize()
            raise RuntimeError("Could not start Microsoft Word. Is it installed?") from e
        self.app.Visible = False
        self.app.DisplayAlerts = 0  # wdAlertsNone
        return self

    def convert(self, src: Path, dst: Path):
        doc = self.app.Documents.Open(
            str(src.resolve()), ConfirmConversions=False, ReadOnly=True,
            AddToRecentFiles=False, NoEncodingDialog=True,
        )
        try:
            doc.ExportAsFixedFormat(OutputFileName=str(dst.resolve()), ExportFormat=17)  # 17 = PDF
        finally:
            doc.Close(False)

    def __exit__(self, *exc):
        import pythoncom

        try:
            self.app.Quit(0)  # wdDoNotSaveChanges
        except Exception:
            pass
        pythoncom.CoUninitialize()
        return False


def word_to_pdf(src: Path, out_dir: Path, word: WordApp, log) -> Path:
    final = unique_path(out_dir / f"{src.stem}.pdf")
    log("  converting with Microsoft Word")
    word.convert(src, final)
    if not final.exists():
        raise RuntimeError("Word did not produce a PDF.")
    return final


def ocr_page(page, lang: str) -> str:
    import pytesseract
    from PIL import Image

    pix = page.get_pixmap(dpi=OCR_DPI, alpha=False)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    return pytesseract.image_to_string(img, lang=lang)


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
    import io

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


def pdf_to_word(src: Path, out_dir: Path, ocr_mode: str, lang: str, keep_breaks: bool, log, progress) -> Path:
    """
    ocr_mode: "Auto"      -> text PDFs keep their layout (pdf2docx, full build only); scanned pages are OCR'd
              "Force OCR" -> every page is rasterised and OCR'd
              "Off"       -> never OCR
    """

    final = unique_path(out_dir / f"{src.stem}.docx")
    doc = fitz.open(str(src))
    try:
        if doc.needs_pass:
            raise RuntimeError("PDF is password-protected.")
        n = len(doc)
        has_text = [len(p.get_text().strip()) > 20 for p in doc]

        # Full build: fully digital PDF -> layout-preserving conversion
        if HAS_PDF2DOCX and ocr_mode != "Force OCR" and all(has_text):
            doc.close()
            log("  text layer found, converting with layout preserved")
            cv = Pdf2DocxConverter(str(src))
            try:
                cv.convert(str(final))
            finally:
                cv.close()
            return final

        # Page-by-page path (scanned or mixed PDFs)
        use_ocr = ocr_mode in ("Auto", "Force OCR")
        if use_ocr:
            if not configure_tesseract():
                raise RuntimeError("Tesseract OCR not found. Install it (see the top of this file).")
            log(f"  running OCR ({lang}) on {'all' if ocr_mode == 'Force OCR' else 'scanned'} pages")
        elif not any(has_text):
            log("  no text layer and OCR is off: output will be empty")
        if not HAS_PDF2DOCX and any(has_text) and ocr_mode != "Force OCR":
            log("  lite converter: text, bold/italic and images kept; tables and columns simplified")

        from docx import Document
        from docx.shared import Pt

        out = Document()
        first = doc[0].rect  # match the first page's size, with 0.75-inch margins
        sec = out.sections[0]
        sec.page_width, sec.page_height = Pt(first.width), Pt(first.height)
        sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Pt(54)

        for i, page in enumerate(doc):
            if ocr_mode != "Force OCR" and has_text[i]:
                add_page_simple(out, page, keep_breaks)
            else:
                add_text(out, ocr_page(page, lang) if use_ocr else "", keep_breaks)
            if i < n - 1:
                out.add_page_break()
            progress((i + 1) / n)
        out.save(str(final))
        return final
    finally:
        if not doc.is_closed:
            doc.close()


def pdf_to_searchable(src: Path, out_dir: Path, ocr_mode: str, lang: str, log, progress) -> Path:
    """
    Add an invisible OCR text layer so a scanned PDF becomes searchable/selectable.
    ocr_mode: "Auto"      -> pages that already have text are copied untouched
              "Force OCR" -> every page is re-OCR'd
    Scanned pages are re-encoded as JPEG (300 DPI) with Tesseract's text layer on top.
    """
    import pytesseract
    from PIL import Image

    if not configure_tesseract():
        raise RuntimeError("Tesseract OCR not found. Install it (see the top of this file).")

    final = unique_path(out_dir / f"{src.stem}_searchable.pdf")
    doc = fitz.open(str(src))
    out = fitz.open()
    try:
        if doc.needs_pass:
            raise RuntimeError("PDF is password-protected.")
        n = len(doc)
        ocr_count = 0
        log(f"  running OCR ({lang})")
        with tempfile.TemporaryDirectory() as tmp:
            for i, page in enumerate(doc):
                has_text = len(page.get_text().strip()) > 20
                if has_text and ocr_mode != "Force OCR":
                    out.insert_pdf(doc, from_page=i, to_page=i)  # already searchable
                else:
                    pix = page.get_pixmap(dpi=OCR_DPI, alpha=False)
                    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                    jpg = os.path.join(tmp, f"p{i}.jpg")
                    img.save(jpg, "JPEG", quality=85, dpi=(OCR_DPI, OCR_DPI))
                    pdf_bytes = pytesseract.image_to_pdf_or_hocr(jpg, extension="pdf", lang=lang)
                    ocr_doc = fitz.open("pdf", pdf_bytes)
                    new = out.new_page(width=page.rect.width, height=page.rect.height)
                    new.show_pdf_page(new.rect, ocr_doc, 0)  # scale to the original page size
                    ocr_doc.close()
                    ocr_count += 1
                progress((i + 1) / n)
        if ocr_count == 0:
            log("  every page already had text; nothing needed OCR (use Force OCR to redo)")
        else:
            log(f"  OCR'd {ocr_count} of {n} page(s)")
        out.save(str(final), garbage=3, deflate=True)
        return final
    finally:
        out.close()
        if not doc.is_closed:
            doc.close()


# ----------------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------------
_APP_BASES = (ctk.CTk, TkinterDnD.DnDWrapper) if HAS_DND else (ctk.CTk,)


class App(*_APP_BASES):
    def __init__(self):
        super().__init__()
        if HAS_DND:
            self.TkdndVersion = TkinterDnD._require(self)
        self.title("Doc ⇄ PDF Converter (OCR)" + ("" if HAS_PDF2DOCX else " – Lite"))
        w, h = 820, 640  # opening size
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")  # open centred on screen
        self.minsize(720, 560)
        ctk.set_appearance_mode("system")
        ctk.set_default_color_theme("blue")

        self.files: list[Path] = []
        self.msgs: queue.Queue = queue.Queue()
        self.busy = False

        self._build_ui()
        self.after(100, self._poll_queue)

    # ---- UI construction --------------------------------------------------
    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)
        self.grid_rowconfigure(5, weight=1)

        # Mode
        top = ctk.CTkFrame(self, fg_color="transparent")
        top.grid(row=0, column=0, padx=20, pady=(20, 8), sticky="ew")
        top.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(top, text="Doc ⇄ PDF Converter", font=ctk.CTkFont(size=22, weight="bold")).grid(
            row=0, column=0, sticky="w"
        )
        self.mode_var = ctk.StringVar(value=MODE_W2P)
        self.mode_btn = ctk.CTkSegmentedButton(
            top, values=[MODE_W2P, MODE_P2W, MODE_SRCH], variable=self.mode_var, command=self._on_mode_change
        )
        self.mode_btn.grid(row=1, column=0, columnspan=2, pady=(10, 0), sticky="ew")

        # File buttons
        btns = ctk.CTkFrame(self, fg_color="transparent")
        btns.grid(row=1, column=0, padx=20, pady=4, sticky="ew")
        ctk.CTkButton(btns, text="Add files…", width=110, command=self.add_files).pack(side="left")
        ctk.CTkButton(btns, text="Add folder…", width=110, command=self.add_folder).pack(side="left", padx=8)
        ctk.CTkButton(
            btns, text="Clear", width=80, fg_color="transparent", border_width=1,
            text_color=("gray10", "gray90"), command=self.clear_files,
        ).pack(side="left")
        self.count_label = ctk.CTkLabel(btns, text="0 files")
        self.count_label.pack(side="right")

        # File list
        self.list_frame = ctk.CTkScrollableFrame(self, label_text="Files to convert")
        self.list_frame.grid(row=2, column=0, padx=20, pady=4, sticky="nsew")
        self.list_frame.grid_columnconfigure(0, weight=1)

        # Options
        opts = ctk.CTkFrame(self)
        opts.grid(row=3, column=0, padx=20, pady=8, sticky="ew")
        opts.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(opts, text="OCR:").grid(row=0, column=0, padx=12, pady=(12, 4), sticky="w")
        self.ocr_var = ctk.StringVar(value="Auto")
        self.ocr_menu = ctk.CTkOptionMenu(opts, values=["Auto", "Force OCR", "Off"], variable=self.ocr_var, width=130)
        self.ocr_menu.grid(row=0, column=1, padx=4, pady=(12, 4), sticky="w")

        ctk.CTkLabel(opts, text="OCR language:").grid(row=0, column=2, padx=(20, 4), pady=(12, 4), sticky="e")
        self.lang_box = ctk.CTkComboBox(opts, values=["eng", "eng+hin", "eng+mal", "hin", "mal"], width=140)
        self.lang_box.set("eng")
        self.lang_box.grid(row=0, column=3, padx=(4, 12), pady=(12, 4), sticky="e")

        self.keep_breaks = ctk.CTkSwitch(opts, text="Keep original line breaks (poetry / drama)")
        self.keep_breaks.grid(row=1, column=0, columnspan=4, padx=12, pady=(4, 12), sticky="w")

        # Output folder
        out = ctk.CTkFrame(self, fg_color="transparent")
        out.grid(row=4, column=0, padx=20, pady=4, sticky="ew")
        out.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(out, text="Save to:").grid(row=0, column=0, padx=(0, 8))
        self.out_entry = ctk.CTkEntry(out, placeholder_text="Same folder as each source file")
        self.out_entry.grid(row=0, column=1, sticky="ew")
        ctk.CTkButton(out, text="Browse…", width=90, command=self.choose_output).grid(row=0, column=2, padx=(8, 0))

        # Log
        self.log_box = ctk.CTkTextbox(self, height=100, state="disabled")
        self.log_box.grid(row=5, column=0, padx=20, pady=8, sticky="nsew")

        # Convert + progress
        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.grid(row=6, column=0, padx=20, pady=(0, 20), sticky="ew")
        bottom.grid_columnconfigure(1, weight=1)
        self.convert_btn = ctk.CTkButton(
            bottom, text="Convert", width=140, height=38,
            font=ctk.CTkFont(size=15, weight="bold"), command=self.start_conversion,
        )
        self.convert_btn.grid(row=0, column=0)
        self.progress = ctk.CTkProgressBar(bottom)
        self.progress.set(0)
        self.progress.grid(row=0, column=1, padx=16, sticky="ew")

        if HAS_DND:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self._on_drop)

        self._on_mode_change(MODE_W2P)

    # ---- File handling ------------------------------------------------------
    def _current_ext(self):
        return WORD_EXT if self.mode_var.get() == MODE_W2P else PDF_EXT

    def _on_mode_change(self, _=None):
        mode = self.mode_var.get()
        if mode == MODE_P2W:
            self.ocr_menu.configure(values=["Auto", "Force OCR", "Off"])
        elif mode == MODE_SRCH:
            self.ocr_menu.configure(values=["Auto", "Force OCR"])
            if self.ocr_var.get() == "Off":
                self.ocr_var.set("Auto")
        ocr_on = "normal" if mode in (MODE_P2W, MODE_SRCH) else "disabled"
        self.ocr_menu.configure(state=ocr_on)
        self.lang_box.configure(state=ocr_on)
        self.keep_breaks.configure(state="normal" if mode == MODE_P2W else "disabled")
        self.clear_files()

    def add_files(self):
        ext = self._current_ext()
        pattern = " ".join(f"*{e}" for e in ext)
        label = "Word documents" if ext == WORD_EXT else "PDF files"
        paths = filedialog.askopenfilenames(title="Select files", filetypes=[(label, pattern)])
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
            self.log(f"Ignored (not {'/'.join(ext)}): {', '.join(ignored)}")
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
            self._refresh_list()

    def clear_files(self):
        if self.busy:
            return
        self.files.clear()
        self._refresh_list()

    def _refresh_list(self):
        for child in self.list_frame.winfo_children():
            child.destroy()
        if not self.files:
            hint = (
                "Drag & drop files or folders here, or use the buttons above"
                if HAS_DND
                else "Use the buttons above to add files\n(optional: pip install tkinterdnd2 for drag & drop)"
            )
            ctk.CTkLabel(self.list_frame, text=hint, text_color="gray50", pady=30).grid(sticky="ew")
        for p in self.files:
            row = ctk.CTkFrame(self.list_frame, fg_color="transparent")
            row.grid(sticky="ew", pady=1)
            row.grid_columnconfigure(0, weight=1)
            ctk.CTkLabel(row, text=str(p), anchor="w").grid(row=0, column=0, sticky="ew")
            ctk.CTkButton(
                row, text="✕", width=28, height=24, fg_color="transparent",
                text_color=("gray20", "gray80"), hover_color=("gray80", "gray30"),
                command=lambda x=p: self.remove_file(x),
            ).grid(row=0, column=1)
            self.list_frame.grid_columnconfigure(0, weight=1)
        n = len(self.files)
        self.count_label.configure(text=f"{n} file{'s' if n != 1 else ''}")

    def choose_output(self):
        folder = filedialog.askdirectory(title="Choose output folder")
        if folder:
            self.out_entry.delete(0, "end")
            self.out_entry.insert(0, folder)

    # ---- Logging / queue ------------------------------------------------------
    def log(self, text: str):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", text + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _poll_queue(self):
        try:
            while True:
                kind, value = self.msgs.get_nowait()
                if kind == "log":
                    self.log(value)
                elif kind == "progress":
                    self.progress.set(value)
                elif kind == "done":
                    self._finish(value)
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)

    # ---- Conversion -------------------------------------------------------------
    def start_conversion(self):
        if self.busy:
            return
        if not self.files:
            messagebox.showinfo("Nothing to convert", "Add at least one file first.")
            return
        out_dir = self.out_entry.get().strip()
        if out_dir and not Path(out_dir).is_dir():
            messagebox.showerror("Output folder", "That output folder does not exist.")
            return

        self.busy = True
        self.convert_btn.configure(state="disabled", text="Converting…")
        self.progress.set(0)
        settings = dict(
            mode=self.mode_var.get(),
            files=list(self.files),
            out_dir=Path(out_dir) if out_dir else None,
            ocr_mode=self.ocr_var.get(),
            lang=self.lang_box.get().strip() or "eng",
            keep_breaks=bool(self.keep_breaks.get()),
        )
        threading.Thread(target=self._worker, args=(settings,), daemon=True).start()

    def _worker(self, s):
        post = self.msgs.put
        log = lambda t: post(("log", t))
        files, total = s["files"], len(s["files"])
        ok = failed = 0

        word = None
        if s["mode"] == MODE_W2P:  # start Word once for the whole batch
            try:
                word = WordApp().__enter__()
            except Exception as e:
                log(f"✗ {e}")
                post(("done", (0, total)))
                return

        try:
            for idx, src in enumerate(files, 1):
                log(f"[{idx}/{total}] {src.name}")
                out_dir = s["out_dir"] or src.parent
                base = (idx - 1) / total
                try:
                    prog = lambda frac, b=base: post(("progress", b + frac / total))
                    if s["mode"] == MODE_W2P:
                        result = word_to_pdf(src, out_dir, word, log)
                    elif s["mode"] == MODE_P2W:
                        result = pdf_to_word(src, out_dir, s["ocr_mode"], s["lang"], s["keep_breaks"], log, prog)
                    else:
                        result = pdf_to_searchable(src, out_dir, s["ocr_mode"], s["lang"], log, prog)
                    log(f"  ✓ saved: {result}")
                    ok += 1
                except Exception as e:  # keep going with the remaining files
                    failed += 1
                    log(f"  ✗ failed: {e}")
                    log(traceback.format_exc(limit=1).strip())
                post(("progress", idx / total))
        finally:
            if word is not None:
                word.__exit__(None, None, None)  # always close Word

        log(f"\nDone. {ok} converted, {failed} failed.")
        post(("done", (ok, failed)))

    def _finish(self, result):
        self.busy = False
        self.convert_btn.configure(state="normal", text="Convert")
        ok, failed = result
        if failed:
            messagebox.showwarning("Finished with errors", f"{ok} converted, {failed} failed. See the log.")
        else:
            messagebox.showinfo("Finished", f"All {ok} file(s) converted.")


if __name__ == "__main__":
    App().mainloop()
