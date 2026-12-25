"""PDF -> Excel converter. Runs 100% on this computer: no uploads, no network."""
import os
import queue
import socket
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, ttk

import converter

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    BaseTk, HAVE_DND = TkinterDnD.Tk, True
except Exception:  # drag & drop is optional; the Browse button always works
    BaseTk, HAVE_DND = tk.Tk, False


def block_network():
    """Belt and braces: any attempt to open a network connection from this app fails."""
    def _deny(*_a, **_k):
        raise OSError("Network access is disabled in this application.")
    for name in ("connect", "connect_ex", "sendto"):
        setattr(socket.socket, name, _deny)
    socket.getaddrinfo = _deny
    socket.create_connection = _deny


class App(BaseTk):
    def __init__(self):
        super().__init__()
        self.title("PDF to Excel (offline)")
        self.geometry("580x620")
        self.minsize(540, 580)
        self.pdf_path = None
        self.last_output = None
        self.cancel_evt = threading.Event()
        self.events = queue.Queue()
        self.ocr_ok, self.langs = converter.ocr_available()
        self._build()
        self.after(100, self._poll)

    # ---- UI -----------------------------------------------------------------
    def _build(self):
        pad = {"padx": 14, "pady": 6}
        self.drop = tk.Label(self, text="Drop a PDF here\nor click to choose a file",
                             relief="groove", bd=2, height=6, cursor="hand2",
                             font=("Segoe UI", 11))
        self.drop.pack(fill="x", **pad)
        self.drop.bind("<Button-1>", lambda _e: self.browse())
        if HAVE_DND:
            self.drop.drop_target_register(DND_FILES)
            self.drop.dnd_bind("<<Drop>>", self._on_drop)
        else:
            self.drop.config(text="Click to choose a PDF\n(drag and drop not available)")

        self.file_lbl = ttk.Label(self, text="No file selected", wraplength=530)
        self.file_lbl.pack(fill="x", **pad)

        opts = ttk.LabelFrame(self, text="Options")
        opts.pack(fill="x", **pad)
        self.v_numbers = tk.BooleanVar(value=True)
        self.v_single = tk.BooleanVar(value=False)
        self.v_ocr = tk.BooleanVar(value=self.ocr_ok)
        ttk.Checkbutton(opts, text="Convert numbers (keeps IDs like 00123 as text)",
                        variable=self.v_numbers).pack(anchor="w", padx=8, pady=2)
        ttk.Checkbutton(opts, text="Combine all pages into one sheet (adds a Page column)",
                        variable=self.v_single).pack(anchor="w", padx=8, pady=2)

        ocr_row = ttk.Frame(opts)
        ocr_row.pack(fill="x", padx=8, pady=2)
        ocr_text = "OCR scanned pages" if self.ocr_ok else "OCR scanned pages (Tesseract not found)"
        cb = ttk.Checkbutton(ocr_row, text=ocr_text, variable=self.v_ocr)
        cb.pack(side="left")
        self.lang_var = tk.StringVar(value="eng" if "eng" in self.langs else (self.langs[0] if self.langs else ""))
        self.lang_box = ttk.Combobox(ocr_row, textvariable=self.lang_var, values=self.langs,
                                     width=10, state="readonly")
        self.lang_box.pack(side="left", padx=8)
        if not self.ocr_ok:
            cb.state(["disabled"])
            self.lang_box.state(["disabled"])

        pw = ttk.LabelFrame(self, text="Passwords (optional)")
        pw.pack(fill="x", **pad)
        self.pdf_pw, self.xl_pw = tk.StringVar(), tk.StringVar()
        ttk.Label(pw, text="PDF is protected, its password:").grid(row=0, column=0, sticky="w", padx=8, pady=3)
        ttk.Entry(pw, textvariable=self.pdf_pw, show="*", width=24).grid(row=0, column=1, padx=8)
        ttk.Label(pw, text="Protect the Excel file with:").grid(row=1, column=0, sticky="w", padx=8, pady=3)
        ttk.Entry(pw, textvariable=self.xl_pw, show="*", width=24).grid(row=1, column=1, padx=8)

        btns = ttk.Frame(self)
        btns.pack(fill="x", **pad)
        self.btn_go = ttk.Button(btns, text="Convert", command=self.start)
        self.btn_go.pack(side="left")
        self.btn_cancel = ttk.Button(btns, text="Cancel", command=self.cancel_evt.set, state="disabled")
        self.btn_cancel.pack(side="left", padx=8)
        self.btn_show = ttk.Button(btns, text="Show in folder", command=self.show_folder, state="disabled")
        self.btn_show.pack(side="left")

        self.bar = ttk.Progressbar(self, mode="determinate")
        self.bar.pack(fill="x", **pad)
        self.status = ttk.Label(self, text="Ready.", wraplength=530, justify="left")
        self.status.pack(fill="x", **pad)
        ttk.Label(self, foreground="gray", wraplength=530,
                  text="Everything runs on this computer. Nothing is uploaded, "
                       "and this app is blocked from using the network.").pack(side="bottom", pady=8)

    # ---- file selection -----------------------------------------------------
    def browse(self):
        path = filedialog.askopenfilename(title="Choose a PDF", filetypes=[("PDF files", "*.pdf")])
        if path:
            self.set_file(path)

    def _on_drop(self, event):
        for p in self.tk.splitlist(event.data):
            if p.lower().endswith(".pdf"):
                self.set_file(p)
                return
        self.status.config(text="Please drop a .pdf file.")

    def set_file(self, path):
        self.pdf_path = Path(path)
        self.file_lbl.config(text=str(self.pdf_path))
        self.status.config(text="Ready.")
        self.bar["value"] = 0
        self.btn_show.state(["disabled"])
        self.pdf_pw.set("")

    # ---- conversion ---------------------------------------------------------
    def start(self):
        if not self.pdf_path:
            self.status.config(text="Choose a PDF first.")
            return
        self.cancel_evt.clear()
        self.btn_go.state(["disabled"])
        self.btn_cancel.state(["!disabled"])
        self.btn_show.state(["disabled"])
        self.bar["value"] = 0
        opts = dict(
            pdf_password=self.pdf_pw.get() or None,
            excel_password=self.xl_pw.get() or None,
            ocr=bool(self.v_ocr.get()) and self.ocr_ok,
            ocr_lang=self.lang_var.get() or "eng",
            convert_numbers=self.v_numbers.get(),
            single_sheet=self.v_single.get(),
        )
        threading.Thread(target=self._worker, args=(self.pdf_path, opts), daemon=True).start()

    def _worker(self, path, opts):
        def prog(done, total, msg):
            self.events.put(("progress", done, total, msg))
        try:
            res = converter.convert(path, progress=prog, cancel=self.cancel_evt, **opts)
            self.events.put(("done", res))
        except converter.Cancelled:
            self.events.put(("cancelled",))
        except converter.ConversionError as e:
            self.events.put(("error", str(e)))
        except Exception as e:  # never show document contents in an error
            self.events.put(("error", f"Unexpected error ({type(e).__name__}). "
                                      "The file may be damaged or unsupported."))

    def _poll(self):
        try:
            while True:
                ev = self.events.get_nowait()
                kind = ev[0]
                if kind == "progress":
                    _, done, total, msg = ev
                    self.bar["maximum"], self.bar["value"] = max(total, 1), done
                    self.status.config(text=msg)
                elif kind == "done":
                    res = ev[1]
                    self.last_output = res.output
                    msg = (f"Saved: {res.output}\n{res.pages} pages: {res.tables} tables, "
                           f"{res.text_pages} text pages, {res.ocr_pages} OCR pages.")
                    if res.warnings:
                        msg += "\n" + "\n".join(res.warnings[:3])
                        if len(res.warnings) > 3:
                            msg += f"\n(+{len(res.warnings) - 3} more warnings)"
                    self.status.config(text=msg)
                    self.bar["value"] = self.bar["maximum"]
                    self.btn_show.state(["!disabled"])
                    self._idle()
                elif kind == "cancelled":
                    self.status.config(text="Cancelled. No file was written.")
                    self._idle()
                elif kind == "error":
                    self.status.config(text=ev[1])
                    self._idle()
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _idle(self):
        self.btn_go.state(["!disabled"])
        self.btn_cancel.state(["disabled"])
        self.pdf_pw.set("")

    def show_folder(self):
        if not self.last_output:
            return
        if os.name == "nt":
            subprocess.Popen(["explorer", "/select,", str(self.last_output)])
        else:
            subprocess.Popen(["xdg-open", str(self.last_output.parent)])


if __name__ == "__main__":
    block_network()
    App().mainloop()
