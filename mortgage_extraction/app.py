"""Windows desktop interface for extracting mortgage PDF tables."""
from pathlib import Path
import logging
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from excel_writer import write_excel
from mortgage_extractor import extract_pdf


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("İpotek PDF → Excel")
        self.root.geometry("850x560")
        self.pdfs: list[Path] = []
        self.output = tk.StringVar()
        self.file_text = tk.StringVar(value="Dosya: —")
        self.page_text = tk.StringVar(value="Sayfa: —")
        self.found_text = tk.StringVar(value="Bulunan İpotek: 0")
        self.error_text = tk.StringVar(value="Hata: 0")
        self.debug = tk.BooleanVar(value=False)
        self.events: queue.Queue = queue.Queue()
        self.running = False
        self._build()
        self.root.after(100, self._poll)
        self.root.protocol("WM_DELETE_WINDOW", self._close)

    def _build(self):
        frame = ttk.Frame(self.root, padding=16)
        frame.pack(fill="both", expand=True)
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(0, 10))
        ttk.Button(buttons, text="PDF Seç", command=self._choose_pdf).pack(side="left", padx=(0, 7))
        ttk.Button(buttons, text="PDF Klasörü Seç", command=self._choose_folder).pack(side="left", padx=(0, 7))
        ttk.Button(buttons, text="Çıktı Excel Konumu", command=self._choose_output).pack(side="left", padx=(0, 7))
        self.start_button = ttk.Button(buttons, text="İşlemi Başlat", command=self._start)
        self.start_button.pack(side="right")
        ttk.Label(frame, text="Seçim:").pack(anchor="w")
        self.selection = tk.StringVar(value="PDF seçilmedi")
        ttk.Label(frame, textvariable=self.selection, wraplength=780).pack(anchor="w", pady=(0, 6))
        ttk.Label(frame, text="Excel:").pack(anchor="w")
        ttk.Entry(frame, textvariable=self.output).pack(fill="x", pady=(0, 8))
        ttk.Checkbutton(frame, text="Şüpheli kayıtları debug.log dosyasına yaz", variable=self.debug).pack(anchor="w", pady=(0, 8))
        self.bar = ttk.Progressbar(frame, mode="determinate", maximum=100)
        self.bar.pack(fill="x", pady=(0, 10))
        status = ttk.Frame(frame)
        status.pack(fill="x", pady=(0, 10))
        for variable in (self.file_text, self.page_text, self.found_text, self.error_text):
            ttk.Label(status, textvariable=variable).pack(side="left", padx=(0, 18))
        ttk.Label(frame, text="Log").pack(anchor="w")
        log_frame = ttk.Frame(frame)
        log_frame.pack(fill="both", expand=True)
        self.log_box = tk.Text(log_frame, state="disabled", wrap="word")
        scrollbar = ttk.Scrollbar(log_frame, command=self.log_box.yview)
        self.log_box.configure(yscrollcommand=scrollbar.set)
        self.log_box.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def _choose_pdf(self):
        filenames = filedialog.askopenfilenames(title="PDF seç", filetypes=[("PDF dosyaları", "*.pdf")])
        if filenames:
            self.pdfs = [Path(name) for name in filenames]
            self.selection.set(", ".join(path.name for path in self.pdfs))
            if not self.output.get():
                self.output.set(str(self.pdfs[0].parent / "Ipotekler.xlsx"))

    def _choose_folder(self):
        name = filedialog.askdirectory(title="PDF klasörü seç")
        if name:
            folder = Path(name)
            self.pdfs = sorted((p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"), key=lambda p: p.name.lower())
            self.selection.set(f"{folder} ({len(self.pdfs)} PDF)")
            if not self.output.get():
                self.output.set(str(folder / "Ipotekler.xlsx"))

    def _choose_output(self):
        name = filedialog.asksaveasfilename(title="Excel çıktı konumu", defaultextension=".xlsx",
                                            filetypes=[("Excel çalışma kitabı", "*.xlsx")])
        if name:
            self.output.set(name)

    def _start(self):
        if self.running:
            return
        if not self.pdfs:
            messagebox.showerror("Eksik seçim", "Önce en az bir PDF seçin.")
            return
        if not self.output.get().strip():
            messagebox.showerror("Eksik seçim", "Excel çıktı konumunu seçin.")
            return
        output = Path(self.output.get().strip())
        if output.suffix.lower() != ".xlsx":
            messagebox.showerror("Geçersiz çıktı", "Çıktı dosyası .xlsx uzantılı olmalı.")
            return
        self.running = True
        self.start_button.configure(state="disabled")
        self.bar["value"] = 0
        threading.Thread(target=self._worker, args=(list(self.pdfs), output, self.debug.get()), daemon=False).start()

    def _worker(self, paths: list[Path], output: Path, debug: bool):
        logger = None
        handler = None
        try:
            if debug:
                output.parent.mkdir(parents=True, exist_ok=True)
                logger = logging.getLogger(f"ipotek.{id(self)}")
                logger.setLevel(logging.DEBUG)
                logger.propagate = False
                handler = logging.FileHandler(output.with_name("debug.log"), encoding="utf-8")
                logger.addHandler(handler)
            all_rows = []
            found = errors = 0
            for path in paths:
                self.events.put(("log", f"[INFO] {path.name} işleniyor"))
                rows, new_found, new_errors = extract_pdf(
                    path, lambda p: self.events.put(("progress", p)),
                    lambda message: self.events.put(("log", message)), logger, found, errors)
                all_rows.extend(rows)
                found += new_found
                errors += new_errors
                self.events.put(("totals", (found, errors)))
            write_excel(all_rows, output)
            self.events.put(("done", (output, found, len(all_rows), errors)))
        except Exception as exc:
            self.events.put(("fatal", str(exc)))
            if logger:
                logger.exception("İşlem başarısız")
        finally:
            if handler and logger:
                logger.removeHandler(handler)
                handler.close()

    def _log(self, message: str):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", message + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _poll(self):
        try:
            while True:
                kind, value = self.events.get_nowait()
                if kind == "log":
                    self._log(value)
                elif kind == "progress":
                    self.file_text.set(f"Dosya: {value.file}")
                    self.page_text.set(f"Sayfa: {value.page} / {value.total_pages}")
                    self.found_text.set(f"Bulunan İpotek: {value.found}")
                    self.error_text.set(f"Hata: {value.errors}")
                    self.bar["value"] = 100 * value.page / max(1, value.total_pages)
                elif kind == "done":
                    output, found, row_count, errors = value
                    self._log(f"[INFO] Tamamlandı: {found} ipotek, {row_count} Excel satırı, {errors} hata — {output}")
                    self.running = False
                    self.start_button.configure(state="normal")
                    messagebox.showinfo("Tamamlandı", f"Excel oluşturuldu:\n{output}\n\n{row_count} kayıt satırı")
                elif kind == "totals":
                    found, errors = value
                    self.found_text.set(f"Bulunan İpotek: {found}")
                    self.error_text.set(f"Hata: {errors}")
                elif kind == "fatal":
                    self._log(f"[ERROR] {value}")
                    self.running = False
                    self.start_button.configure(state="normal")
                    messagebox.showerror("İşlem hatası", value)
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    def _close(self):
        if self.running:
            self._log("[INFO] İşlem sürüyor; tamamlandığında kapatabilirsiniz.")
        else:
            self.root.destroy()


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
