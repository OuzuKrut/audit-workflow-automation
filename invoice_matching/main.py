"""PDF içerik kontrollü fatura eşleştirme uygulaması."""

from __future__ import annotations

import threading
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from config import EXCEL_DIR, PDF_DIR, ensure_project_directories, find_workbook
from matcher import (
    count_excel_updates, count_pdf_renames, create_plan, reconcile_references,
    scan_excel, scan_excel_reference_stats, scan_existing_pdf_references, scan_pdfs, used_mdt_numbers,
)
from operations import append_log, apply_excel_changes, check_plan_reference_maxima, create_backup, rename_pdfs
from pdf_validation import validate_plan
from reporting import export_report, report_path_for
from review_dialog import review_amount_date_candidates, review_suspicious


class InvoiceMatcherApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Kontrollü Fatura PDF Eşleştirme")
        self.root.geometry("1500x760")
        self.root.minsize(1050, 560)

        ensure_project_directories()
        self.status_var = tk.StringVar(value="Bir sheet seçin veya tüm sheetlerde aramayı açın.")
        self.sheet_var = tk.StringVar()
        self.all_sheets_var = tk.BooleanVar(value=False)
        self.preview_button: ttk.Button
        self.apply_button: ttk.Button
        self.sheet_combo: ttk.Combobox
        self.tree: ttk.Treeview
        self.last_context: tuple[Path, Path, object] | None = None
        self._amount_overlays: dict[str, tk.Label] = {}
        self._amount_colors = {
            "TAM EŞLEŞME": ("#c6efce", "#006100"),
            "MUTLAK DEĞER EŞLEŞMESİ": ("#fce4d6", "#9c5700"),
            "EN YAKIN DEĞER": ("#ffeb9c", "#9c6500"),
            "UZAK DEĞER": ("#ffc7ce", "#9c0006"),
        }
        self._treeview_font = ttk.Style().lookup("Treeview", "font") or "TkDefaultFont"

        self._build_ui()
        try:
            self._load_sheet_names()
        except Exception:
            pass

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=12)
        container.pack(fill="both", expand=True)
        container.columnconfigure(1, weight=1)
        container.rowconfigure(4, weight=1)

        ttk.Label(container, text="Excel klasörü:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=5)
        ttk.Label(container, text=str(EXCEL_DIR)).grid(row=0, column=1, columnspan=2, sticky="w", pady=5)

        ttk.Label(container, text="PDF klasörü:").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=5)
        ttk.Label(container, text=str(PDF_DIR)).grid(row=1, column=1, columnspan=2, sticky="w", pady=5)

        ttk.Label(container, text="Sheet seç:").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=5)
        self.sheet_combo = ttk.Combobox(
            container,
            textvariable=self.sheet_var,
            state="readonly",
            width=30,
        )
        self.sheet_combo.grid(row=2, column=1, sticky="w", pady=5)
        ttk.Checkbutton(
            container,
            text="Tüm sheetlerde ara",
            variable=self.all_sheets_var,
            command=self._toggle_all_sheets,
        ).grid(row=2, column=2, sticky="w", padx=(12, 0), pady=5)

        actions = ttk.Frame(container)
        actions.grid(row=3, column=0, columnspan=3, sticky="w", pady=(8, 10))
        self.preview_button = ttk.Button(actions, text="Önizleme / Dry Run", command=self.preview)
        self.preview_button.pack(side="left", padx=(0, 8))
        self.apply_button = ttk.Button(actions, text="İşlemleri Uygula", command=self.apply, state="disabled")
        self.apply_button.pack(side="left")
        ttk.Label(container, textvariable=self.status_var).grid(row=3, column=1, columnspan=2, sticky="e")

        frame = ttk.Frame(container)
        frame.grid(row=4, column=0, columnspan=3, sticky="nsew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        columns = (
            "pdf", "filename_no", "pdf_invoice", "excel_invoice", "h_match",
            "invoice_check", "match_source", "match_method", "candidate_count",
            "sheet", "rows", "excel_date", "pdf_date", "excel_amount", "amount_check",
            "pdf_amount", "amount_detail", "excel_account_name", "pdf_account_name",
            "account_check", "expected_no", "pdf_check", "date_check", "result",
            "reason", "old", "new", "status", "detail",
        )
        headings = {
            "pdf": "PDF",
            "filename_no": "PDF Dosya Adından No",
            "pdf_invoice": "PDF Fatura No",
            "excel_invoice": "Excel Fatura No",
            "h_match": "Fatura No Eşleşmesi",
            "invoice_check": "Fatura No Kontrolü",
            "match_source": "Eşleşme Kaynağı",
            "match_method": "Eşleşme Yöntemi",
            "candidate_count": "Kesin Eşleşme Aday Sayısı",
            "sheet": "SHEET",
            "rows": "Excel Satırları",
            "excel_date": "Excel Tarih",
            "pdf_date": "PDF Tarih",
            "excel_amount": "Excel Tutar",
            "amount_check": "PDF Tutar Kontrolü",
            "pdf_amount": "PDF'de Eşleşen Tutar",
            "amount_detail": "Tutar Detayı",
            "excel_account_name": "Excel Hesap Adı",
            "pdf_account_name": "PDF Hesap Adı",
            "account_check": "Hesap Adı Kontrolü",
            "expected_no": "Beklenen PDF No",
            "pdf_check": "PDF No Kontrolü",
            "date_check": "Tarih Kontrolü",
            "result": "Kontrol Sonucu",
            "reason": "Şüphe Sebebi",
            "old": "ESKİ REF",
            "new": "YENİ REF",
            "status": "DURUM",
            "detail": "DETAY",
        }
        widths = {
            "pdf": 180, "filename_no": 180, "pdf_invoice": 180, "excel_invoice": 220,
            "h_match": 145, "invoice_check": 180, "match_source": 130,
            "match_method": 180, "candidate_count": 145, "sheet": 80, "rows": 100,
            "excel_date": 105, "pdf_date": 105, "excel_amount": 110,
            "amount_check": 180, "pdf_amount": 180, "amount_detail": 420,
            "excel_account_name": 220, "pdf_account_name": 220, "account_check": 180,
            "expected_no": 180, "pdf_check": 125, "date_check": 115, "result": 110,
            "reason": 230, "old": 110, "new": 110, "status": 190, "detail": 300,
        }
        self.tree = ttk.Treeview(frame, columns=columns, show="headings")
        for column in columns:
            self.tree.heading(column, text=headings[column])
            self.tree.column(column, width=widths[column], anchor="w")
        self.tree.grid(row=0, column=0, sticky="nsew")

        vertical = ttk.Scrollbar(frame, orient="vertical", command=self._scroll_tree_y)
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal = ttk.Scrollbar(frame, orient="horizontal", command=self._scroll_tree_x)
        horizontal.grid(row=1, column=0, sticky="ew")
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.tree.bind("<Configure>", self._schedule_amount_overlay_refresh, add="+")
        self.tree.bind("<MouseWheel>", self._schedule_amount_overlay_refresh, add="+")
        self.tree.bind("<Button-4>", self._schedule_amount_overlay_refresh, add="+")
        self.tree.bind("<Button-5>", self._schedule_amount_overlay_refresh, add="+")

    def _scroll_tree_y(self, *args) -> None:
        self.tree.yview(*args)
        self._schedule_amount_overlay_refresh()

    def _scroll_tree_x(self, *args) -> None:
        self.tree.xview(*args)
        self._schedule_amount_overlay_refresh()

    def _forward_tree_scroll(self, event) -> str:
        if getattr(event, "num", None) == 4:
            units = -1
        elif getattr(event, "num", None) == 5:
            units = 1
        else:
            units = -1 if event.delta > 0 else 1
        self.tree.yview_scroll(units, "units")
        self._schedule_amount_overlay_refresh()
        return "break"

    def _select_tree_item(self, _event, item_id: str) -> str:
        self.tree.selection_set(item_id)
        self.tree.focus(item_id)
        return "break"

    def _schedule_amount_overlay_refresh(self, _event=None) -> None:
        if self._amount_overlays:
            self.root.after_idle(self._refresh_amount_overlays)

    def _clear_amount_overlays(self) -> None:
        for label in self._amount_overlays.values():
            label.destroy()
        self._amount_overlays.clear()

    def _refresh_amount_overlays(self) -> None:
        if not self._amount_overlays:
            return
        for item_id, label in self._amount_overlays.items():
            cell_box = self.tree.bbox(item_id, "amount_check")
            if cell_box:
                x, y, width, height = cell_box
                label.place(x=x, y=y, width=width, height=height)
            else:
                label.place_forget()

    def _apply_amount_colors(self) -> None:
        self._clear_amount_overlays()
        for item_id in self.tree.get_children(""):
            amount_check = str(self.tree.set(item_id, "amount_check") or "").strip()
            colors = self._amount_colors.get(amount_check)
            if colors is None:
                continue
            background, foreground = colors
            label = tk.Label(
                self.tree,
                text=amount_check,
                anchor="w",
                font=self._treeview_font,
                background=background,
                foreground=foreground,
                borderwidth=0,
                highlightthickness=0,
                padx=5,
            )
            label.bind("<Button-1>", lambda event, item_id=item_id: self._select_tree_item(event, item_id))
            label.bind("<MouseWheel>", self._forward_tree_scroll)
            label.bind("<Button-4>", self._forward_tree_scroll)
            label.bind("<Button-5>", self._forward_tree_scroll)
            self._amount_overlays[item_id] = label
        self._refresh_amount_overlays()

    def _toggle_all_sheets(self) -> None:
        self.sheet_combo.configure(state="disabled" if self.all_sheets_var.get() else "readonly")

    def _load_sheet_names(self, workbook: Path | None = None) -> None:
        if workbook is None:
            workbook = find_workbook()
        options = {"read_only": True}
        if workbook.suffix.lower() == ".xlsm":
            options["keep_vba"] = True
        excel_workbook = load_workbook(workbook, **options)
        try:
            sheet_names = list(excel_workbook.sheetnames)
        finally:
            excel_workbook.close()

        selected = self.sheet_var.get().strip()
        self.sheet_combo.configure(values=sheet_names)
        if selected not in sheet_names:
            self.sheet_var.set("")

    def _validate_inputs(self) -> tuple[Path, Path, str | None] | None:
        try:
            workbook = find_workbook()
            self._load_sheet_names(workbook)
        except (FileNotFoundError, RuntimeError) as error:
            messagebox.showerror("Excel dosyası", str(error))
            return None
        except Exception as error:
            messagebox.showerror("Excel dosyası", f"Excel sheet isimleri okunamadı: {error}")
            return None

        if self.all_sheets_var.get():
            return workbook, PDF_DIR, None

        selected_sheet = self.sheet_var.get().strip()
        if not selected_sheet:
            messagebox.showerror("Sheet seçimi", "Lütfen bir sheet seçin.")
            return None
        return workbook, PDF_DIR, selected_sheet

    def _set_busy(self, busy: bool) -> None:
        state = "disabled" if busy else "normal"
        self.preview_button.configure(state=state)
        self.apply_button.configure(
            state="disabled" if busy else ("normal" if self.last_context else "disabled")
        )

    @staticmethod
    def _row_values(item) -> tuple[str, ...]:
        return (
            item.pdf.path.name,
            item.pdf_filename_number,
            item.pdf_invoice_number,
            item.excel_invoice_number,
            item.h_column_match,
            item.invoice_number_check,
            item.match_source,
            item.match_method,
            item.exact_match_candidate_count,
            item.sheet,
            item.excel_rows,
            item.excel_date,
            item.pdf_date,
            item.excel_amount,
            item.amount_check,
            item.found_pdf_amount,
            item.amount_detail,
            item.excel_account_name,
            item.pdf_account_name,
            item.account_check,
            item.expected_pdf_number,
            item.pdf_number_check,
            item.date_check,
            item.verification_status,
            " | ".join(item.suspicion_reasons),
            item.old_reference,
            item.new_reference,
            item.status,
            item.detail,
        )

    def preview(self) -> None:
        inputs = self._validate_inputs()
        if inputs is None:
            return
        workbook, pdf_directory, sheet_name = inputs
        self._set_busy(True)
        self.status_var.set("DRY RUN hazırlanıyor...")
        self._clear_amount_overlays()
        for row in self.tree.get_children():
            self.tree.delete(row)
        threading.Thread(
            target=self._preview_worker,
            args=(workbook, pdf_directory, sheet_name),
            daemon=True,
        ).start()

    def _preview_worker(self, workbook: Path, pdf_directory: Path, sheet_name: str | None) -> None:
        try:
            excel_scan = scan_excel(workbook, sheet_name=sheet_name)
            # Build the complete reference-column/PDF reservation pool before planning any records.
            excel_references, excel_counts = scan_excel_reference_stats(workbook, sheet_name=sheet_name)
            excel_scan.existing_references.update(excel_references)
            pdf_references = scan_existing_pdf_references(pdf_directory)
            excel_used = used_mdt_numbers(excel_references)
            pdf_used = used_mdt_numbers(pdf_references)
            def number_list(numbers):
                return "[" + ", ".join(f"{number:03d}" for number in numbers) + "]"
            debug_sheets = sorted(set(excel_used) | set(pdf_used))
            if sheet_name is not None:
                debug_sheets = [sheet_name]
            for sheet in debug_sheets:
                combined = sorted(set(excel_used.get(sheet, [])) | set(pdf_used.get(sheet, [])))
                excel_numbers = set(excel_used.get(sheet, []))
                pdf_numbers = set(pdf_used.get(sheet, []))
                excel_max = max(excel_numbers, default=None)
                pdf_max = max(pdf_numbers, default=None)
                next_number = max(excel_max or 0, pdf_max or 0) + 1
                append_log(pdf_directory, f"Selected sheet: {sheet}")
                reference_column = get_column_letter(excel_scan.reference_columns[sheet])
                header_row = excel_scan.reference_header_rows[sheet]
                append_log(pdf_directory, f"Referans sütunu bulundu: {reference_column} (başlık satırı {header_row})")
                append_log(pdf_directory, f"Excel {reference_column} sütununda bulunan MDT sayısı: {excel_counts.get(sheet, 0)}")
                append_log(pdf_directory, f"Excel maksimum MDT: {excel_max if excel_max is not None else 'YOK'}")
                append_log(pdf_directory, f"PDF maksimum MDT: {pdf_max if pdf_max is not None else 'YOK'}")
                append_log(pdf_directory, f"Başlangıç yeni MDT: {next_number if next_number <= 999 else 'YOK (001-999 dolu)'}")
                append_log(
                    pdf_directory,
                    f"[DRY RUN] {sheet} için kullanımda olan MDT numaraları: {number_list(combined)} "
                    f"(Excel {reference_column}: {number_list(excel_used.get(sheet, []))}; "
                    f"PDF: {number_list(pdf_used.get(sheet, []))})",
                )
            pdfs = scan_pdfs(pdf_directory)
            plan = create_plan(pdfs, excel_scan, pdf_directory)
            validate_plan(plan)
            reconcile_references(plan)
            report_path = report_path_for()
            suspicious_count = sum(item.verification_status == "ŞÜPHELİ" for item in plan.items)
            export_report(
                plan,
                report_path,
                {
                    "Planlanan PDF yeniden adlandırma": count_pdf_renames(plan),
                    "Güncellenecek Excel hücresi": count_excel_updates(plan),
                    "Şüpheli kayıt": suspicious_count,
                    "Mod": "DRY RUN",
                },
            )
            for item in plan.items:
                append_log(
                    pdf_directory,
                    f"[DRY RUN] {item.pdf.path.name} -> {item.target_filename or '-'} "
                    f"[{item.match_method or '-'}] [{item.status}] [{item.verification_status}]",
                )
            self.root.after(
                0,
                lambda: self._preview_finished(workbook, pdf_directory, plan, report_path),
            )
        except Exception as error:
            self.root.after(0, lambda error=error: self._worker_error(error))

    def _preview_finished(self, workbook: Path, pdf_directory: Path, plan, report_path: Path) -> None:
        self.last_context = (workbook, pdf_directory, plan)
        self._set_busy(False)
        suspicious_count = sum(item.verification_status == "ŞÜPHELİ" for item in plan.items)
        self.status_var.set(
            f"DRY RUN tamamlandı. Rapor: {report_path.name} | "
            f"{count_pdf_renames(plan)} PDF, {count_excel_updates(plan)} Excel hücresi, "
            f"{suspicious_count} şüpheli"
        )
        for item in plan.items:
            self.tree.insert("", "end", values=self._row_values(item))
        self._apply_amount_colors()

    def apply(self) -> None:
        if self.last_context is None:
            return
        workbook, pdf_directory, plan = self.last_context
        amount_candidates = [
            item for item in plan.items
            if item.status in {
                "ADAY SEÇİMİ BEKLİYOR",
                "ŞÜPHELİ - MUTLAK TUTAR EŞLEŞMESİ",
            }
        ]
        if amount_candidates:
            if not review_amount_date_candidates(self.root, amount_candidates):
                return
            reconcile_references(plan)
            self._clear_amount_overlays()
            for row in self.tree.get_children():
                self.tree.delete(row)
            for item in plan.items:
                self.tree.insert("", "end", values=self._row_values(item))
            self._apply_amount_colors()
        suspicious = [
            item
            for item in plan.items
            if item.status in {"YENİ REF BEKLİYOR", "EŞLEŞTİ", "MEVCUT REF"}
            and item.verification_status == "ŞÜPHELİ"
            and item.manual_decision != "ATLA"
        ]

        if suspicious:
            if not review_suspicious(self.root, suspicious):
                return
            reconcile_references(plan)
            self._start_apply(workbook, pdf_directory, plan)
            return

        reconcile_references(plan)
        pdf_count = count_pdf_renames(plan)
        excel_count = count_excel_updates(plan)
        proceed = messagebox.askyesno(
            "İşlemleri uygula",
            f"{pdf_count} PDF yeniden adlandırılacak ve {excel_count} Excel satırı güncellenecek.\n\n"
            "Devam etmek istiyor musunuz?",
        )
        if proceed:
            self._start_apply(workbook, pdf_directory, plan)

    def _start_apply(self, workbook: Path, pdf_directory: Path, plan) -> None:
        self._set_busy(True)
        self.status_var.set("APPLY çalışıyor...")
        threading.Thread(
            target=self._apply_worker,
            args=(workbook, pdf_directory, plan),
            daemon=True,
        ).start()

    def _apply_worker(self, workbook: Path, pdf_directory: Path, plan) -> None:
        try:
            check_plan_reference_maxima(workbook, plan)
            backup = create_backup(workbook)
            updated = apply_excel_changes(workbook, plan)
            renamed = rename_pdfs(plan)
            append_log(pdf_directory, f"[BACKUP] {backup.name}")
            for item in plan.items:
                if item.manual_decision == "ONAY":
                    append_log(
                        pdf_directory,
                        f"MANUEL ONAY {item.pdf.path.name} -> {item.target_filename or '-'}",
                    )
                elif item.manual_decision == "ATLA":
                    append_log(
                        pdf_directory,
                        f"MANUEL ATLA {item.pdf.path.name} -> {item.target_filename or '-'}",
                    )
            append_log(
                pdf_directory,
                f"[APPLY] {renamed} PDF yeniden adlandırıldı, {updated} Excel hücresi güncellendi",
            )
            report_path = report_path_for()
            export_report(
                plan,
                report_path,
                {
                    "Uygulanan PDF yeniden adlandırma": renamed,
                    "Güncellenen Excel hücresi": updated,
                    "Mod": "APPLY",
                },
            )
            self.root.after(
                0,
                lambda: self._apply_finished(report_path, renamed, updated),
            )
        except Exception as error:
            self.root.after(0, lambda error=error: self._worker_error(error))

    def _apply_finished(self, report_path: Path, renamed: int, updated: int) -> None:
        self._set_busy(False)
        self.status_var.set(
            f"APPLY tamamlandı. {renamed} PDF, {updated} Excel hücresi. "
            f"Rapor: {report_path.name}"
        )
        self._clear_amount_overlays()
        for row in self.tree.get_children():
            self.tree.delete(row)
        if self.last_context:
            for item in self.last_context[2].items:
                self.tree.insert("", "end", values=self._row_values(item))
        messagebox.showinfo("Tamamlandı", f"İşlemler tamamlandı.\nRapor: {report_path}")

    def _worker_error(self, error: Exception) -> None:
        self._set_busy(False)
        self.status_var.set("Hata oluştu.")
        messagebox.showerror("Hata", str(error))


def main() -> None:
    root = tk.Tk()
    InvoiceMatcherApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
