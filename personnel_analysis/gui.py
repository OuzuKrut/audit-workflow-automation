"""Tkinter masaüstü arayüzü."""

from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from aggregator import analyze_pdfs, collect_pdf_paths
from excel_exporter import export_report
from validators import validate_report


class SGKApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("SGK Personel Otomasyonu")
        self.geometry("900x620")
        self.minsize(760, 520)
        self.input_paths: list[str] = []
        self.output_dir = tk.StringVar(value=str(Path.home() / "Desktop" / "SGK_Personel_Otomasyonu" / "raporlar"))
        self.ocr_enabled = tk.BooleanVar(value=False)
        self.status = tk.StringVar(value="PDF dosyası veya klasör seçin.")
        self.last_output: Path | None = None
        self._queue: queue.Queue = queue.Queue()
        self._build()

    def _build(self) -> None:
        root = ttk.Frame(self, padding=16)
        root.pack(fill="both", expand=True)
        ttk.Label(root, text="SGK SİGORTALI HİZMET LİSTESİ RAPORU", font=("Segoe UI", 16, "bold")).pack(anchor="w", pady=(0, 14))
        source_frame = ttk.LabelFrame(root, text="Girdi")
        source_frame.pack(fill="x", pady=6)
        ttk.Button(source_frame, text="PDF Dosyaları Seç", command=self.choose_files).grid(row=0, column=0, padx=8, pady=8, sticky="w")
        ttk.Button(source_frame, text="PDF Klasörü Seç", command=self.choose_folder).grid(row=0, column=1, padx=8, pady=8, sticky="w")
        self.source_label = ttk.Label(source_frame, text="Henüz seçim yapılmadı", width=88)
        self.source_label.grid(row=1, column=0, columnspan=3, padx=8, pady=(0, 8), sticky="w")
        ttk.Label(source_frame, text="Çıktı klasörü:").grid(row=2, column=0, padx=8, pady=8, sticky="w")
        ttk.Entry(source_frame, textvariable=self.output_dir, width=72).grid(row=2, column=1, columnspan=2, padx=8, pady=8, sticky="ew")
        ttk.Button(source_frame, text="Seç", command=self.choose_output).grid(row=2, column=3, padx=8, pady=8)
        source_frame.columnconfigure(2, weight=1)

        options = ttk.Frame(root)
        options.pack(fill="x", pady=8)
        ttk.Checkbutton(options, text="Metin katmanı olmayan sayfalarda OCR kullan", variable=self.ocr_enabled).pack(side="left")
        self.start_button = ttk.Button(options, text="Analizi Başlat", command=self.start_analysis)
        self.start_button.pack(side="right", padx=4)
        self.open_button = ttk.Button(options, text="Excel Dosyasını Aç", command=self.open_output, state="disabled")
        self.open_button.pack(side="right", padx=4)

        progress_frame = ttk.LabelFrame(root, text="İşlem durumu")
        progress_frame.pack(fill="both", expand=True, pady=6)
        self.progress = ttk.Progressbar(progress_frame, mode="determinate")
        self.progress.pack(fill="x", padx=10, pady=10)
        self.log = tk.Text(progress_frame, height=20, state="disabled", wrap="word")
        self.log.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        ttk.Label(root, textvariable=self.status).pack(anchor="w", pady=(4, 0))

    def choose_files(self) -> None:
        files = filedialog.askopenfilenames(title="SGK PDF dosyalarını seçin", filetypes=[("PDF", "*.pdf"), ("Tümü", "*.*")])
        if files:
            self.input_paths = list(files)
            self._update_source_label()

    def choose_folder(self) -> None:
        folder = filedialog.askdirectory(title="PDF klasörünü seçin")
        if folder:
            self.input_paths = [folder]
            self._update_source_label()

    def choose_output(self) -> None:
        folder = filedialog.askdirectory(title="Çıktı klasörünü seçin")
        if folder:
            self.output_dir.set(folder)

    def _update_source_label(self) -> None:
        paths = collect_pdf_paths(self.input_paths)
        self.source_label.configure(text=f"{len(paths)} PDF bulundu: " + (", ".join(p.name for p in paths[:3]) + (" ..." if len(paths) > 3 else "")))

    def _write_log(self, text: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def start_analysis(self) -> None:
        paths = collect_pdf_paths(self.input_paths)
        if not paths:
            messagebox.showwarning("Eksik girdi", "En az bir PDF dosyası veya PDF klasörü seçin.")
            return
        self.start_button.configure(state="disabled")
        self.open_button.configure(state="disabled")
        self.progress.configure(value=0, maximum=len(paths))
        self._write_log("Analiz başlatıldı.")
        threading.Thread(target=self._worker, args=(paths,), daemon=True).start()

    def _worker(self, paths: list[Path]) -> None:
        try:
            def callback(done: int, total: int, message: str) -> None:
                self.after(0, lambda: (self.progress.configure(value=done), self.status.set(message), self._write_log(message)))
            report = analyze_pdfs(paths, ocr_enabled=self.ocr_enabled.get(), progress_callback=callback)
            report.warnings.extend(validate_report(report))
            output = export_report(report, self.output_dir.get())
            self._queue.put(("ok", output, report))
        except Exception as exc:
            self._queue.put(("error", exc, None))
        self.after(100, self._poll_result)

    def _poll_result(self) -> None:
        try:
            kind, value, report = self._queue.get_nowait()
        except queue.Empty:
            self.after(100, self._poll_result)
            return
        self.start_button.configure(state="normal")
        if kind == "error":
            self.status.set("İşlem başarısız.")
            self._write_log(f"HATA: {value}")
            messagebox.showerror("Analiz hatası", str(value))
            return
        self.last_output = value
        self.progress.configure(value=self.progress["maximum"])
        self.status.set(f"Tamamlandı. Uyarı sayısı: {len(report.warnings)}")
        self._write_log(f"Excel oluşturuldu: {value}")
        self.open_button.configure(state="normal")
        messagebox.showinfo("Tamamlandı", f"Rapor oluşturuldu.\n\n{value}\n\nUyarı sayısı: {len(report.warnings)}")

    def open_output(self) -> None:
        if self.last_output and self.last_output.exists():
            os.startfile(self.last_output)


def run_gui() -> None:
    app = SGKApp()
    app.mainloop()
