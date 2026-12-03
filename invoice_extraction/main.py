"""Tkinter desktop application for exporting PDF invoices to Excel."""
from __future__ import annotations

from datetime import datetime
from pathlib import Path
import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from excel_writer import write_invoices
from pdf_reference_linker import link_workbook_references
from invoice_parser import InvoiceData, parse_invoice


class InvoiceApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("PDF Faturalarını Excel'e Aktar")
        self.root.geometry("900x760")
        self.root.minsize(760, 650)
        self.files: dict[str, Path] = {}
        self.output_path: Path | None = None
        self.events: queue.Queue = queue.Queue()
        self.busy = False
        self.reference_workbook_path: Path | None = None
        self.reference_pdf_folder: Path | None = None
        self.reference_output_path: Path | None = None
        self._build_ui()
        self.root.after(100, self._poll_events)

    def _build_ui(self) -> None:
        outer = ttk.Frame(self.root, padding=16)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text="PDF Faturalarını Excel'e Aktar", font=("Segoe UI", 15, "bold")).pack(anchor="w")
        ttk.Label(
            outer, text="PDF faturalarını seçin; her fatura Excel'de tek satır olarak kaydedilir."
        ).pack(anchor="w", pady=(3, 12))

        actions = ttk.Frame(outer)
        actions.pack(fill="x", pady=(0, 10))
        self.add_files_button = ttk.Button(actions, text="PDF Seç", command=self._select_files)
        self.add_files_button.pack(side="left", padx=(0, 8))
        self.add_folder_button = ttk.Button(actions, text="Klasör Seç", command=self._select_folder)
        self.add_folder_button.pack(side="left", padx=(0, 8))
        self.create_button = ttk.Button(actions, text="Excel Oluştur", command=self._create_excel)
        self.create_button.pack(side="left", padx=(0, 8))
        self.open_button = ttk.Button(actions, text="Excel'i Aç", command=self._open_excel, state="disabled")
        self.open_button.pack(side="left")

        reference_frame = ttk.LabelFrame(outer, text="PDF Referans Bağlantıları", padding=8)
        reference_frame.pack(fill="x", pady=(0, 10))
        self.reference_excel_path_var = tk.StringVar(value="")
        self.reference_pdf_folder_var = tk.StringVar(value="")
        reference_frame.columnconfigure(1, weight=1)

        self.link_excel_button = ttk.Button(reference_frame, text="Excel Seç", command=self._select_reference_excel)
        self.link_excel_button.grid(row=0, column=0, sticky="w", padx=(0, 8), pady=3)
        self.reference_excel_entry = ttk.Entry(reference_frame, textvariable=self.reference_excel_path_var, state="readonly")
        self.reference_excel_entry.grid(row=0, column=1, sticky="ew", pady=3)

        self.link_pdf_folder_button = ttk.Button(reference_frame, text="PDF Klasörü Seç", command=self._select_reference_folder)
        self.link_pdf_folder_button.grid(row=1, column=0, sticky="w", padx=(0, 8), pady=3)
        self.reference_pdf_folder_entry = ttk.Entry(reference_frame, textvariable=self.reference_pdf_folder_var, state="readonly")
        self.reference_pdf_folder_entry.grid(row=1, column=1, sticky="ew", pady=3)

        link_actions = ttk.Frame(reference_frame)
        link_actions.grid(row=2, column=0, columnspan=2, sticky="w", pady=(5, 0))
        self.link_create_button = ttk.Button(link_actions, text="Bağlantıları Oluştur", command=self._create_reference_links, state="disabled")
        self.link_create_button.pack(side="left", padx=(0, 8))
        self.link_open_button = ttk.Button(link_actions, text="Excel'i Aç", command=self._open_linked_excel, state="disabled")
        self.link_open_button.pack(side="left")
        list_frame = ttk.LabelFrame(outer, text="Seçilen Dosyalar", padding=8)
        list_frame.pack(fill="both", expand=True)
        self.file_list = tk.Listbox(list_frame, height=14, activestyle="dotbox", font=("Segoe UI", 10))
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.file_list.yview)
        self.file_list.configure(yscrollcommand=scrollbar.set)
        self.file_list.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        bottom = ttk.Frame(outer)
        bottom.pack(fill="x", pady=(10, 0))
        self.status = tk.StringVar(value="PDF dosyası ekleyin.")
        ttk.Label(bottom, textvariable=self.status).pack(side="left", fill="x", expand=True)
        self.progress = ttk.Progressbar(bottom, mode="determinate", length=180)
        self.progress.pack(side="right")

    def _add_paths(self, paths: list[str | Path]) -> None:
        for item in paths:
            path = Path(item)
            if path.is_file() and path.suffix.lower() == ".pdf":
                self.files.setdefault(str(path.resolve()).casefold(), path.resolve())
        self._refresh_list()

    def _refresh_list(self) -> None:
        self.file_list.delete(0, tk.END)
        for path in self.files.values():
            self.file_list.insert(tk.END, path.name)
        count = len(self.files)
        self.status.set(f"{count} PDF seçildi." if count else "PDF dosyası ekleyin.")

    def _select_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="PDF faturalarını seçin",
            filetypes=[("PDF dosyaları", "*.pdf"), ("Tüm dosyalar", "*.*")],
        )
        if paths:
            self._add_paths(list(paths))

    def _select_folder(self) -> None:
        folder = filedialog.askdirectory(title="PDF faturalarının bulunduğu klasörü seçin")
        if not folder:
            return
        paths = sorted(
            (path for path in Path(folder).iterdir() if path.is_file() and path.suffix.lower() == ".pdf"),
            key=lambda path: path.name.casefold(),
        )
        self._add_paths(paths)
        if not paths:
            messagebox.showinfo("PDF bulunamadı", "Seçilen klasörde PDF dosyası bulunamadı.")

    def _select_reference_excel(self) -> None:
        selected = filedialog.askopenfilename(
            title="Excel dosyasını seçin",
            filetypes=[("Excel çalışma kitapları", "*.xlsx *.xlsm")],
        )
        if selected:
            self.reference_workbook_path = Path(selected).resolve()
            self.reference_excel_path_var.set(str(self.reference_workbook_path))
            self.reference_output_path = None
            self._update_link_controls()

    def _select_reference_folder(self) -> None:
        selected = filedialog.askdirectory(title="PDF dosyalarının bulunduğu ana klasörü seçin")
        if selected:
            self.reference_pdf_folder = Path(selected).resolve()
            self.reference_pdf_folder_var.set(str(self.reference_pdf_folder))
            self.reference_output_path = None
            self._update_link_controls()

    def _update_link_controls(self) -> None:
        can_create = self.reference_workbook_path is not None and self.reference_pdf_folder is not None
        self.link_create_button.configure(state="normal" if can_create and not self.busy else "disabled")
        self.link_open_button.configure(
            state="normal" if self.reference_output_path is not None and not self.busy else "disabled"
        )

    def _create_reference_links(self) -> None:
        if not self.reference_workbook_path or not self.reference_pdf_folder or self.busy:
            return
        source = self.reference_workbook_path
        extension = source.suffix.lower()
        if extension not in {".xlsx", ".xlsm"}:
            messagebox.showerror("Desteklenmeyen dosya", "Yalnızca .xlsx ve .xlsm dosyaları desteklenir.")
            return

        output = filedialog.asksaveasfilename(
            title="Bağlantılı Excel kopyasını kaydedin",
            initialdir=str(source.parent),
            initialfile=f"{source.stem}_linkli{source.suffix}",
            defaultextension=source.suffix,
            filetypes=[("Excel çalışma kitabı", f"*{source.suffix}")],
        )
        if not output:
            return
        output_path = Path(output).expanduser().resolve()
        if os.path.normcase(str(output_path)).casefold() == os.path.normcase(str(source)).casefold():
            messagebox.showwarning(
                "Farklı dosya adı seçin",
                "Kaynak çalışma kitabı korunur. Bağlantıları farklı bir dosya adıyla kaydedin.",
            )
            return
        if output_path.suffix.lower() != extension:
            messagebox.showwarning("Uzantı eşleşmiyor", "Çıktı dosyasının uzantısı kaynak dosyayla aynı olmalıdır.")
            return

        self.reference_output_path = None
        self._set_busy(True)
        self.progress.configure(mode="indeterminate")
        self.progress.start(12)
        self.status.set("PDF klasörü taranıyor ve referanslar eşleştiriliyor...")
        threading.Thread(
            target=self._process_reference_links,
            args=(source, self.reference_pdf_folder, output_path),
            daemon=True,
        ).start()

    def _process_reference_links(self, source: Path, pdf_folder: Path, output: Path) -> None:
        try:
            result = link_workbook_references(source, pdf_folder, output)
            self.events.put(("link_done", str(result.output_path), result.linked_cells))
        except Exception as error:
            self.events.put(("link_error", str(error)))

    def _open_linked_excel(self) -> None:
        if not self.reference_output_path or not self.reference_output_path.exists():
            messagebox.showwarning("Dosya bulunamadı", "Önce bağlantıları oluşturun.")
            return
        try:
            os.startfile(self.reference_output_path)
        except Exception as error:
            messagebox.showerror("Dosya açılamadı", str(error))

    def _set_busy(self, busy: bool) -> None:
        self.busy = busy
        state = "disabled" if busy else "normal"
        for button in (
            self.add_files_button,
            self.add_folder_button,
            self.create_button,
            self.link_excel_button,
            self.link_pdf_folder_button,
        ):
            button.configure(state=state)
        self.open_button.configure(state="normal" if self.output_path and not busy else "disabled")
        self._update_link_controls()

    def _create_excel(self) -> None:
        if self.busy:
            return
        paths = list(self.files.values())
        if not paths:
            messagebox.showwarning("PDF seçilmedi", "Önce bir veya daha fazla PDF dosyası seçin.")
            return

        output = filedialog.asksaveasfilename(
            title="Excel dosyasını kaydedin",
            defaultextension=".xlsx",
            initialfile=f"Faturalar_{datetime.now():%Y%m%d_%H%M%S}.xlsx",
            filetypes=[("Excel çalışma kitabı", "*.xlsx")],
        )
        if not output:
            return

        self.output_path = None
        self.open_button.configure(state="disabled")
        self._set_busy(True)
        self.progress.configure(maximum=len(paths), value=0)
        self.status.set("Faturalar işleniyor...")
        threading.Thread(target=self._process, args=(paths, Path(output)), daemon=True).start()

    def _process(self, paths: list[Path], output: Path) -> None:
        invoices: list[InvoiceData] = []
        for index, path in enumerate(paths, start=1):
            self.events.put(("progress", index, len(paths), path.name))
            try:
                invoices.append(parse_invoice(path))
            except Exception:
                invoices.append(InvoiceData(reference=path.stem))
        try:
            saved = write_invoices(invoices, output, source_paths=paths)
            self.events.put(("done", str(saved), len(invoices)))
        except Exception as error:
            self.events.put(("error", str(error)))

    def _poll_events(self) -> None:
        try:
            while True:
                event = self.events.get_nowait()
                if event[0] == "progress":
                    _, current, total, name = event
                    self.progress.configure(maximum=total, value=current - 1)
                    self.status.set(f"İşleniyor ({current}/{total}): {name}")
                elif event[0] == "done":
                    _, output, count = event
                    self.progress.configure(value=len(self.files))
                    self.output_path = Path(output)
                    self._set_busy(False)
                    self.status.set(f"Tamamlandı: {count} fatura işlendi.")
                    message = f"{count} fatura tek Excel dosyasına kaydedildi."
                    messagebox.showinfo("Excel oluşturuldu", message)
                elif event[0] == "link_done":
                    _, output, linked = event
                    self.progress.stop()
                    self.progress.configure(mode="determinate", maximum=1, value=0)
                    self.reference_output_path = Path(output)
                    self._set_busy(False)
                    self.status.set("Referans bağlantıları oluşturuldu.")
                    messagebox.showinfo(
                        "İşlem tamamlandı",
                        f"İşlem tamamlandı. {linked} PDF bağlantısı oluşturuldu.",
                    )
                elif event[0] == "link_error":
                    _, detail = event
                    self.progress.stop()
                    self.progress.configure(mode="determinate", maximum=1, value=0)
                    self._set_busy(False)
                    self.status.set("Bağlantılar oluşturulamadı.")
                    messagebox.showerror("Bağlantılar oluşturulamadı", detail)
                elif event[0] == "error":
                    _, detail = event
                    self._set_busy(False)
                    self.status.set("Excel dosyası oluşturulamadı.")
                    messagebox.showerror("Excel oluşturulamadı", detail)
        except queue.Empty:
            pass
        self.root.after(100, self._poll_events)

    def _open_excel(self) -> None:
        if not self.output_path or not self.output_path.exists():
            messagebox.showwarning("Dosya bulunamadı", "Önce Excel dosyası oluşturun.")
            return
        try:
            os.startfile(self.output_path)
        except Exception as error:
            messagebox.showerror("Dosya açılamadı", str(error))


def main() -> None:
    root = tk.Tk()
    InvoiceApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()