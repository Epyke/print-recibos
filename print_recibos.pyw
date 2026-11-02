"""
Print payslips (recibos de vencimento).

Each PDF page holds two receipts side by side (ORIGINAL | DUPLICADO).
This program crops each page to one half, scales it to a full A4 portrait
page, and prints it one-sided, black & white, on the selected printer.

 - Choose a printer from the dropdown; each printer remembers its own default copies.
 - Exceptions: if a name (e.g. "Geraldo") appears on a receipt, that receipt
   gets the exception's copy count instead of the printer default.
 - Settings are saved to print_recibos_config.json next to this file.

Requires: pip install pymupdf pywin32 pillow
"""
import json
import os
import sys
import re
import threading
import unicodedata
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pymupdf
import win32con
import win32gui
import win32print
import win32ui
from PIL import Image, ImageWin

VERSION = "1.0.0"

# next to the .exe when packaged with PyInstaller (its __file__ is in a temp folder), else next to this script
_APP_DIR = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
CONFIG_PATH = os.path.join(_APP_DIR, "print_recibos_config.json")
NOT_FOUND = "(name not found)"
PRINT_DPI = 300

# GetDeviceCaps indices
PHYSICALWIDTH, PHYSICALHEIGHT, PHYSICALOFFSETX, PHYSICALOFFSETY = 110, 111, 112, 113


def norm(s: str) -> str:
    """Lowercase, strip accents and collapse spaces for tolerant name matching."""
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().lower()


def load_config() -> dict:
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_config(cfg: dict) -> None:
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2, ensure_ascii=False)
    except Exception as e:
        messagebox.showwarning("Config", f"Could not save settings:\n{e}")


def list_printers() -> list[str]:
    flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    return [p[2] for p in win32print.EnumPrinters(flags)]


def open_prefs(printer: str) -> None:
    """Open the driver's own Printing Preferences (saved as this user's defaults, which we use)."""
    import subprocess
    subprocess.Popen(["rundll32", "printui.dll,PrintUIEntry", "/e", "/n", printer])


# ---------------------------------------------------------------- PDF logic

def half_rect(page: pymupdf.Page, side: str) -> pymupdf.Rect:
    r = page.rect
    mid = r.x0 + r.width / 2
    if r.width < r.height:  # already portrait: use whole page
        return r
    return pymupdf.Rect(r.x0, r.y0, mid, r.y1) if side == "left" else pymupdf.Rect(mid, r.y0, r.x1, r.y1)


def receipt_name(text: str) -> str:
    """Employee line looks like '001  Adelino Siano Fernandes'."""
    m = re.search(r"^\s*\d{3}\s{2,}(\S.*?)\s*$", text, re.M)
    return m.group(1) if m else NOT_FOUND


def analyse(pdf_path: str, side: str) -> list[dict]:
    doc = open_pdf(pdf_path)
    out = []
    for i, page in enumerate(doc):
        text = page.get_text(clip=half_rect(page, side))
        out.append({"index": i, "name": receipt_name(text), "text": norm(text)})
    doc.close()
    return out


def copies_for(receipt: dict, default: int, exceptions: list[tuple[str, int]]) -> tuple[int, str | None]:
    for name, n in exceptions:
        if name and norm(name) in receipt["text"]:
            return n, name
    return default, None


def _windows_fonts() -> dict[str, str]:
    """'tahoma bold' -> 'C:\\Windows\\Fonts\\tahomabd.ttf' (TrueType files only)."""
    import winreg
    fonts_dir = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    found = {}
    for hive, key in ((winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
                      (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")):
        try:
            k = winreg.OpenKey(hive, key)
        except OSError:
            continue
        i = 0
        while True:
            try:
                name, file, _ = winreg.EnumValue(k, i)
            except OSError:
                break
            i += 1
            if not str(file).lower().endswith(".ttf"):
                continue
            path = file if os.path.isabs(file) else os.path.join(fonts_dir, file)
            found[re.sub(r"\s*\(.*\)$", "", name).strip().lower()] = path
    return found


_FONT_CACHE: dict[str, bytes] = {}


def open_pdf(path: str) -> pymupdf.Document:
    """Open the PDF and embed any fonts it only references by name (e.g. Tahoma),
    using the copies installed in Windows. Without this, the renderer substitutes
    a different font and stretches the letters (the fat 'I' in 'RECIBO').
    Only the in-memory copy is changed, never the file."""
    doc = pymupdf.open(path)
    sysfonts = None
    done = set()
    for page in doc:
        for xref, ext, ftype, basefont, *_ in page.get_fonts():
            if xref in done or ext != "n/a" or ftype != "TrueType":
                continue
            done.add(xref)
            fd = doc.xref_get_key(xref, "FontDescriptor")
            if fd[0] != "xref":
                continue
            fd_xref = int(fd[1].split()[0])
            if sysfonts is None:
                sysfonts = _windows_fonts()
            # 'Tahoma,Bold' / 'ABCDEF+Tahoma-Bold' -> 'tahoma bold'
            base = basefont.split("+")[-1]
            key = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", base.replace(",", " ").replace("-", " ")).lower()
            key = re.sub(r"\s+", " ", key).replace("bolditalic", "bold italic").strip()
            font_file = sysfonts.get(key)
            if not font_file:
                continue
            try:
                if font_file not in _FONT_CACHE:
                    with open(font_file, "rb") as f:
                        _FONT_CACHE[font_file] = f.read()
                data = _FONT_CACHE[font_file]
                stream_xref = doc.get_new_xref()
                doc.update_object(stream_xref, "<<>>")
                doc.update_stream(stream_xref, data)
                doc.xref_set_key(stream_xref, "Length1", str(len(data)))
                doc.xref_set_key(fd_xref, "FontFile2", f"{stream_xref} 0 R")
                # the PDF flags the font as "symbolic" (4), which maps codes 1:1 and loses
                # characters such as € (code 128); mark it as a normal text font (32)
                doc.xref_set_key(fd_xref, "Flags", "32")
            except Exception:
                pass  # keep the substitute font rather than fail
    return doc


A4_MARGIN_PT = 20 # white border kept around the receipt on every side (~7 mm)


def content_rect(page: pymupdf.Page, side: str) -> pymupdf.Rect:
    """Bounding box of what is actually printed inside the chosen half
    (the receipts are not centred inside their halves in the PDF)."""
    half = half_rect(page, side)
    pix = page.get_pixmap(clip=half, dpi=144, colorspace=pymupdf.csGRAY, alpha=False)
    w, h, s = pix.width, pix.height, pix.samples
    dark_cols = [x for x in range(w) if any(s[y * w + x] < 230 for y in range(0, h, 2))]
    dark_rows = [y for y in range(h) if any(s[y * w + x] < 230 for x in range(0, w, 2))]
    if not dark_cols or not dark_rows:
        return half
    k = half.width / w
    return pymupdf.Rect(half.x0 + dark_cols[0] * k, half.y0 + dark_rows[0] * k,
                        half.x0 + (dark_cols[-1] + 1) * k, half.y0 + (dark_rows[-1] + 1) * k)


def add_a4_page(dst: pymupdf.Document, src: pymupdf.Document, page_no: int, side: str) -> pymupdf.Page:
    """Put the receipt, scaled up as much as possible, exactly in the centre of a new A4 page."""
    a4 = pymupdf.paper_rect("a4")
    clip = content_rect(src[page_no], side)
    avail_w, avail_h = a4.width - 2 * A4_MARGIN_PT, a4.height - 2 * A4_MARGIN_PT
    scale = min(avail_w / clip.width, avail_h / clip.height)
    w, h = clip.width * scale, clip.height * scale
    x0, y0 = (a4.width - w) / 2, (a4.height - h) / 2
    p = dst.new_page(width=a4.width, height=a4.height)
    p.show_pdf_page(pymupdf.Rect(x0, y0, x0 + w, y0 + h), src, page_no, clip=clip)
    return p


def render_a4(src: pymupdf.Document, page_no: int, side: str) -> Image.Image:
    tmp = pymupdf.open()
    page = add_a4_page(tmp, src, page_no, side)
    pix = page.get_pixmap(dpi=PRINT_DPI, colorspace=pymupdf.csGRAY, alpha=False)
    img = Image.frombytes("L", (pix.width, pix.height), pix.samples)
    tmp.close()
    return img


def export_pdf(pdf_path: str, side: str, out_path: str) -> None:
    """Cropped A4 version (one copy of each) for checking without printing."""
    src = open_pdf(pdf_path)
    dst = pymupdf.open()
    for page in src:
        add_a4_page(dst, src, page.number, side)
    dst.save(out_path)
    dst.close()
    src.close()


# ---------------------------------------------------------------- printing

def make_devmode(printer: str):
    h = win32print.OpenPrinter(printer)
    try:
        dm = None
        for level in (9, 8, 2):  # per-user prefs first, then global defaults
            try:
                dm = win32print.GetPrinter(h, level)["pDevMode"]
            except Exception:
                dm = None
            if dm is not None:
                break
        if dm is None:
            raise RuntimeError("printer has no default settings (DEVMODE)")
        dm.PaperSize = win32con.DMPAPER_A4
        dm.Orientation = win32con.DMORIENT_PORTRAIT
        dm.Duplex = win32con.DMDUP_SIMPLEX
        dm.Color = win32con.DMCOLOR_MONOCHROME
        dm.Copies = 1
        dm.Fields |= (win32con.DM_PAPERSIZE | win32con.DM_ORIENTATION | win32con.DM_DUPLEX
                      | win32con.DM_COLOR | win32con.DM_COPIES)
        win32print.DocumentProperties(0, h, printer, dm, dm,
                                      win32con.DM_IN_BUFFER | win32con.DM_OUT_BUFFER)
        # some drivers (e.g. Konica Universal) reset these during validation; force them again
        dm.Color = win32con.DMCOLOR_MONOCHROME
        dm.Duplex = win32con.DMDUP_SIMPLEX
        dm.PaperSize = win32con.DMPAPER_A4
        return dm
    finally:
        win32print.ClosePrinter(h)


def print_job(printer: str, pdf_path: str, side: str, plan: list[tuple[int, int]], title: str, progress=None):
    """plan = [(page_index, copies), ...]; copies of the same receipt are printed together."""
    dm = make_devmode(printer)
    hdc = win32gui.CreateDC("WINSPOOL", printer, dm)
    dc = win32ui.CreateDCFromHandle(hdc)
    doc = open_pdf(pdf_path)
    try:
        # map the whole A4 image onto the whole physical sheet, so the centre of the
        # image is the centre of the paper (printer origin is the printable-area corner)
        phys_w, phys_h = dc.GetDeviceCaps(PHYSICALWIDTH), dc.GetDeviceCaps(PHYSICALHEIGHT)
        off_x, off_y = dc.GetDeviceCaps(PHYSICALOFFSETX), dc.GetDeviceCaps(PHYSICALOFFSETY)
        x, y, w, h = -off_x, -off_y, phys_w, phys_h
        dc.StartDoc(title)
        total = sum(n for _, n in plan)
        done = 0
        for idx, n in plan:
            if n <= 0:
                continue
            img = render_a4(doc, idx, side)
            dib = ImageWin.Dib(img)
            for _ in range(n):
                dc.StartPage()
                dib.draw(dc.GetHandleOutput(), (x, y, x + w, y + h))
                dc.EndPage()
                done += 1
                if progress:
                    progress(done, total)
        dc.EndDoc()
    except Exception:
        try:
            dc.AbortDoc()
        except Exception:
            pass
        raise
    finally:
        doc.close()
        dc.DeleteDC()


# ---------------------------------------------------------------- GUI

LANGUAGES = {"en": "English", "pt": "Português (Portugal)"}

TEXTS = {
    "en": {
        "title": "Print payslips",
        "language": "Language:",
        "pdf": "PDF",
        "browse": "Browse…",
        "keep": "  Keep:",
        "left": "Left (ORIGINAL)",
        "right": "Right (DUPLICADO)",
        "printer": "Printer",
        "printers_err_title": "Printers",
        "printers_err": "Could not list printers:\n{e}",
        "default_copies": "Default copies:",
        "preferences": "Preferences…",
        "exceptions": "Exceptions (if the name appears on a receipt, use these copies instead)",
        "name_contains": "Name contains",
        "copies_col": "Copies",
        "name": "Name:",
        "copies": "Copies:",
        "add_update": "Add / update",
        "remove": "Remove selected",
        "receipts": "Receipts in this PDF",
        "print": "Print",
        "save_pdf": "Save cropped PDF…",
        "ready": "Ready",
        "loaded": "{n} receipts loaded",
        "pdf_err": "Could not read PDF:\n{e}",
        "page": "Page",
        "employee": "Employee",
        "not_found": "(name not found)",
        "total": "TOTAL sheets  (* = exception)",
        "choose_pdf": "Choose a PDF first.",
        "a4_suffix": " A4.pdf",
        "saved": "Saved {f}",
        "export": "Export",
        "load_pdf": "Load a PDF first.",
        "choose_printer": "Choose a printer.",
        "sheets": "• {p}: {n} sheets",
        "nothing": "Nothing to print (all copies are 0).",
        "confirm": "Print A4, one-sided, black & white:\n\n",
        "printing_on": "Printing on {p}…",
        "errors": "Finished with errors",
        "sent": "Sent to printer(s)",
        "config": "Settings",
        "config_err": "Could not save settings:\n{e}",
    },
    "pt": {
        "title": "Imprimir recibos de vencimento",
        "language": "Idioma:",
        "pdf": "PDF",
        "browse": "Procurar…",
        "keep": "  Manter:",
        "left": "Esquerda (ORIGINAL)",
        "right": "Direita (DUPLICADO)",
        "printer": "Impressora",
        "printers_err_title": "Impressoras",
        "printers_err": "Não foi possível listar as impressoras:\n{e}",
        "default_copies": "Cópias por defeito:",
        "preferences": "Preferências…",
        "exceptions": "Exceções (se o nome aparecer num recibo, usar estas cópias)",
        "name_contains": "Nome contém",
        "copies_col": "Cópias",
        "name": "Nome:",
        "copies": "Cópias:",
        "add_update": "Adicionar / atualizar",
        "remove": "Remover selecionada",
        "receipts": "Recibos neste PDF",
        "print": "Imprimir",
        "save_pdf": "Guardar PDF recortado…",
        "ready": "Pronto",
        "loaded": "{n} recibos carregados",
        "pdf_err": "Não foi possível ler o PDF:\n{e}",
        "page": "Pág.",
        "employee": "Funcionário",
        "not_found": "(nome não encontrado)",
        "total": "TOTAL de folhas  (* = exceção)",
        "choose_pdf": "Escolha primeiro um PDF.",
        "a4_suffix": " A4.pdf",
        "saved": "Guardado: {f}",
        "export": "Exportar",
        "load_pdf": "Carregue primeiro um PDF.",
        "choose_printer": "Escolha uma impressora.",
        "sheets": "• {p}: {n} folhas",
        "nothing": "Nada para imprimir (todas as cópias são 0).",
        "confirm": "Imprimir em A4, só frente, a preto e branco:\n\n",
        "printing_on": "A imprimir em {p}…",
        "errors": "Terminado com erros",
        "sent": "Enviado para a impressora",
        "config": "Definições",
        "config_err": "Não foi possível guardar as definições:\n{e}",
    },
}


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.geometry("820x720")
        self.minsize(700, 580)
        self.cfg = load_config()
        self.lang = self.cfg.get("language", "pt") if self.cfg.get("language") in TEXTS else "pt"
        self.receipts: list[dict] = []

        self.pdf_var = tk.StringVar(value=self.cfg.get(
            "last_pdf", ""))
        self.side_var = tk.StringVar(value=self.cfg.get("side", "left"))
        self.status_var = tk.StringVar()

        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.build_ui()

    def t(self, key: str, **kw) -> str:
        s = TEXTS[self.lang].get(key) or TEXTS["en"][key]
        return s.format(**kw) if kw else s

    def build_ui(self):
        for w in self.winfo_children():
            w.destroy()
        self.title(f"{self.t('title')}  v{VERSION}")
        self.status_var.set(self.t("ready"))
        self._build_language_bar()
        self._build_file_frame()
        self._build_printers_frame()
        self._build_exceptions_frame()
        self._build_preview_frame()
        self._build_bottom()
        if self.pdf_var.get() and os.path.exists(self.pdf_var.get()):
            self.reload()

    # ---- layout
    def _build_language_bar(self):
        f = ttk.Frame(self)
        f.pack(fill="x", padx=8, pady=(6, 0))
        self.lang_var = tk.StringVar(value=LANGUAGES[self.lang])
        cb = ttk.Combobox(f, textvariable=self.lang_var, values=list(LANGUAGES.values()),
                          state="readonly", width=22)
        cb.pack(side="right")
        cb.bind("<<ComboboxSelected>>", self.on_language_change)
        ttk.Label(f, text=self.t("language")).pack(side="right", padx=4)

    def on_language_change(self, _event=None):
        new = next(k for k, v in LANGUAGES.items() if v == self.lang_var.get())
        if new == self.lang:
            return
        self.save_state()          # keep printers/exceptions when the window is rebuilt
        self.lang = new
        self.cfg["language"] = new
        save_config(self.cfg)
        self.build_ui()

    def _build_file_frame(self):
        f = ttk.LabelFrame(self, text=self.t("pdf"))
        f.pack(fill="x", padx=8, pady=(4, 4))
        ttk.Entry(f, textvariable=self.pdf_var).pack(side="left", fill="x", expand=True, padx=4, pady=4)
        ttk.Button(f, text=self.t("browse"), command=self.browse).pack(side="left", padx=2)
        ttk.Label(f, text=self.t("keep")).pack(side="left")
        ttk.Radiobutton(f, text=self.t("left"), value="left", variable=self.side_var,
                        command=self.reload).pack(side="left")
        ttk.Radiobutton(f, text=self.t("right"), value="right", variable=self.side_var,
                        command=self.reload).pack(side="left", padx=(0, 4))

    def _build_printers_frame(self):
        f = ttk.LabelFrame(self, text=self.t("printer"))
        f.pack(fill="x", padx=8, pady=4)
        saved = self.cfg.get("printers", {})
        try:
            names = list_printers()
            default = win32print.GetDefaultPrinter()
        except Exception as e:
            names, default = [], ""
            messagebox.showerror(self.t("printers_err_title"), self.t("printers_err", e=e))
        # remembered default copies for every printer
        self.printer_copies = {n: int(saved.get(n, {}).get("copies", 2)) for n in names}
        last = self.cfg.get("printer")
        self.printer_var = tk.StringVar(value=last if last in names else (default if default in names else (names[0] if names else "")))
        self.copies_var = tk.IntVar(value=self.printer_copies.get(self.printer_var.get(), 2))

        self.printer_cb = ttk.Combobox(f, textvariable=self.printer_var, values=names, state="readonly", width=45)
        self.printer_cb.pack(side="left", fill="x", expand=True, padx=4, pady=4)
        self.printer_cb.bind("<<ComboboxSelected>>", self.on_printer_change)
        ttk.Label(f, text=self.t("default_copies")).pack(side="left", padx=(8, 2))
        sp = ttk.Spinbox(f, from_=0, to=99, width=5, textvariable=self.copies_var, command=self.on_copies_change)
        sp.pack(side="left", padx=2)
        sp.bind("<KeyRelease>", lambda e: self.on_copies_change())
        ttk.Button(f, text=self.t("preferences"), command=lambda: open_prefs(self.printer_var.get())).pack(side="left", padx=4)

    def on_printer_change(self, _event=None):
        self.copies_var.set(self.printer_copies.get(self.printer_var.get(), 2))
        self.refresh_preview()

    def on_copies_change(self):
        try:
            self.printer_copies[self.printer_var.get()] = max(0, int(self.copies_var.get()))
        except (tk.TclError, ValueError):
            return
        self.refresh_preview()

    def _build_exceptions_frame(self):
        f = ttk.LabelFrame(self, text=self.t("exceptions"))
        f.pack(fill="x", padx=8, pady=4)
        left = ttk.Frame(f)
        left.pack(side="left", fill="both", expand=True, padx=4, pady=4)
        self.exc_tree = ttk.Treeview(left, columns=("name", "copies"), show="headings", height=4)
        self.exc_tree.heading("name", text=self.t("name_contains"))
        self.exc_tree.heading("copies", text=self.t("copies_col"))
        self.exc_tree.column("copies", width=70, anchor="center", stretch=False)
        self.exc_tree.pack(fill="both", expand=True)
        for name, n in self.cfg.get("exceptions", []):
            self.exc_tree.insert("", "end", values=(name, n))

        right = ttk.Frame(f)
        right.pack(side="left", fill="y", padx=4, pady=4)
        self.exc_name = tk.StringVar()
        self.exc_copies = tk.IntVar(value=1)
        ttk.Label(right, text=self.t("name")).grid(row=0, column=0, sticky="w")
        # dropdown of the employees found in the PDF (you can still type any name)
        self.exc_cb = ttk.Combobox(right, textvariable=self.exc_name, width=32)
        self.exc_cb.grid(row=0, column=1, pady=1)
        self.exc_cb.bind("<Return>", lambda ev: self.add_exception())
        # clicking an exception puts it back in the fields to edit its copies
        self.exc_tree.bind("<<TreeviewSelect>>", self.on_exception_select)
        ttk.Label(right, text=self.t("copies")).grid(row=1, column=0, sticky="w")
        ttk.Spinbox(right, from_=0, to=99, width=5, textvariable=self.exc_copies).grid(row=1, column=1, sticky="w")
        ttk.Button(right, text=self.t("add_update"), command=self.add_exception).grid(row=2, column=0, columnspan=2, sticky="ew", pady=(4, 1))
        ttk.Button(right, text=self.t("remove"), command=self.remove_exception).grid(row=3, column=0, columnspan=2, sticky="ew")

    def _build_preview_frame(self):
        f = ttk.LabelFrame(self, text=self.t("receipts"))
        f.pack(fill="both", expand=True, padx=8, pady=4)
        self.prev = ttk.Treeview(f, show="headings")
        sb = ttk.Scrollbar(f, orient="vertical", command=self.prev.yview)
        self.prev.configure(yscrollcommand=sb.set)
        self.prev.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")

    def _build_bottom(self):
        f = ttk.Frame(self)
        f.pack(fill="x", padx=8, pady=(4, 8))
        self.progress = ttk.Progressbar(f, length=200)
        self.progress.pack(side="left")
        ttk.Label(f, textvariable=self.status_var).pack(side="left", padx=8)
        self.print_btn = ttk.Button(f, text=self.t("print"), command=self.do_print)
        self.print_btn.pack(side="right")
        ttk.Button(f, text=self.t("save_pdf"), command=self.do_export).pack(side="right", padx=6)

    # ---- data
    def exceptions(self) -> list[tuple[str, int]]:
        res = []
        for iid in self.exc_tree.get_children():
            name, n = self.exc_tree.item(iid, "values")
            res.append((str(name), int(n)))
        return res

    def selected_printers(self) -> list[tuple[str, int]]:
        name = self.printer_var.get()
        return [(name, self.printer_copies.get(name, 0))] if name else []

    def add_exception(self):
        name = self.exc_name.get().strip()
        if not name:
            return
        try:
            n = max(0, int(self.exc_copies.get()))
        except (tk.TclError, ValueError):
            n = 1
        for iid in self.exc_tree.get_children():
            if norm(self.exc_tree.item(iid, "values")[0]) == norm(name):
                self.exc_tree.item(iid, values=(name, n))
                break
        else:
            self.exc_tree.insert("", "end", values=(name, n))
        self.exc_name.set("")
        self.exc_copies.set(1)
        self.refresh_preview()

    def on_exception_select(self, _event=None):
        sel = self.exc_tree.selection()
        if sel:
            name, n = self.exc_tree.item(sel[0], "values")
            self.exc_name.set(name)
            self.exc_copies.set(int(n))

    def remove_exception(self):
        for iid in self.exc_tree.selection():
            self.exc_tree.delete(iid)
        self.refresh_preview()

    def browse(self):
        start = os.path.dirname(self.pdf_var.get()) or os.path.expanduser("~\\Documents")
        p = filedialog.askopenfilename(initialdir=start, filetypes=[("PDF", "*.pdf")])
        if p:
            self.pdf_var.set(p)
            self.reload()

    def reload(self):
        path = self.pdf_var.get()
        if not path or not os.path.exists(path):
            self.receipts = []
            self.refresh_preview()
            return
        try:
            self.receipts = analyse(path, self.side_var.get())
            self.status_var.set(self.t("loaded", n=len(self.receipts)))
        except Exception as e:
            self.receipts = []
            messagebox.showerror("PDF", self.t("pdf_err", e=e))
        names = sorted({r["name"] for r in self.receipts if r["name"] != NOT_FOUND}, key=norm)
        self.exc_cb.configure(values=names)
        self.refresh_preview()

    def refresh_preview(self):
        printers = self.selected_printers()
        cols = ["page", "name"] + [f"p{i}" for i in range(len(printers))]
        self.prev.configure(columns=cols)
        self.prev.heading("page", text=self.t("page"))
        self.prev.column("page", width=45, anchor="center", stretch=False)
        self.prev.heading("name", text=self.t("employee"))
        self.prev.column("name", width=260)
        for i, (pname, _) in enumerate(printers):
            self.prev.heading(f"p{i}", text=pname[:22])
            self.prev.column(f"p{i}", width=110, anchor="center")
        self.prev.delete(*self.prev.get_children())
        exc = self.exceptions()
        totals = [0] * len(printers)
        for r in self.receipts:
            name = self.t("not_found") if r["name"] == NOT_FOUND else r["name"]
            vals = [r["index"] + 1, name]
            for i, (_, default) in enumerate(printers):
                n, hit = copies_for(r, default, exc)
                totals[i] += n
                vals.append(f"{n} *" if hit else n)
            self.prev.insert("", "end", values=vals)
        if self.receipts:
            self.prev.insert("", "end", values=["", self.t("total")] + totals)

    # ---- actions
    def do_export(self):
        path = self.pdf_var.get()
        if not os.path.exists(path):
            messagebox.showerror("PDF", self.t("choose_pdf"))
            return
        base = os.path.splitext(path)[0]
        out = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=os.path.basename(base) + self.t("a4_suffix"),
                                           initialdir=os.path.dirname(path), filetypes=[("PDF", "*.pdf")])
        if out:
            try:
                export_pdf(path, self.side_var.get(), out)
                self.status_var.set(self.t("saved", f=os.path.basename(out)))
            except Exception as e:
                messagebox.showerror(self.t("export"), str(e))

    def do_print(self):
        path = self.pdf_var.get()
        if not self.receipts:
            messagebox.showerror(self.t("print"), self.t("load_pdf"))
            return
        printers = self.selected_printers()
        if not printers:
            messagebox.showerror(self.t("print"), self.t("choose_printer"))
            return
        exc = self.exceptions()
        side = self.side_var.get()
        jobs = []
        summary = []
        for pname, default in printers:
            plan = [(r["index"], copies_for(r, default, exc)[0]) for r in self.receipts]
            sheets = sum(n for _, n in plan)
            if sheets:
                jobs.append((pname, plan))
                summary.append(self.t("sheets", p=pname, n=sheets))
        if not jobs:
            messagebox.showinfo(self.t("print"), self.t("nothing"))
            return
        if not messagebox.askyesno(self.t("print"), self.t("confirm") + "\n".join(summary)):
            return
        self.save_state()
        self.print_btn.state(["disabled"])
        title = os.path.basename(path)
        threading.Thread(target=self._print_worker, args=(path, side, jobs, title), daemon=True).start()

    def _print_worker(self, path, side, jobs, title):
        errors = []
        for pname, plan in jobs:
            self.after(0, self.status_var.set, self.t("printing_on", p=pname))

            def prog(done, total):
                self.after(0, lambda: self.progress.configure(maximum=total, value=done))
            try:
                print_job(pname, path, side, plan, title, prog)
            except Exception as e:
                errors.append(f"{pname}: {e}")
        self.after(0, self._print_done, errors)

    def _print_done(self, errors):
        self.print_btn.state(["!disabled"])
        if errors:
            self.status_var.set(self.t("errors"))
            messagebox.showerror(self.t("print"), "\n".join(errors))
        else:
            self.status_var.set(self.t("sent"))

    def save_state(self):
        self.cfg["language"] = self.lang
        self.cfg["last_pdf"] = self.pdf_var.get()
        self.cfg["side"] = self.side_var.get()
        self.cfg["printer"] = self.printer_var.get()
        self.cfg["printers"] = {n: {"copies": c} for n, c in self.printer_copies.items()}
        self.cfg["exceptions"] = self.exceptions()
        save_config(self.cfg)

    def on_close(self):
        self.save_state()
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
