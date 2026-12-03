"""Şüpheli PDF kayıtları için manuel inceleme penceresi."""

from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk

from models import PlanItem
from matcher import _filename_match_is_ambiguous
from pdf_validation import (
    extract_amounts,
    extract_invoice_dates,
    preferred_amounts,
    format_amount,
    format_date,
    normalize_amount,
    normalize_date,
    read_pdf_text,
    validate_item,
)


class SuspiciousReviewDialog:
    def __init__(self, parent: tk.Tk, items: list[PlanItem]):
        self.parent = parent
        self.items = items
        self.index = 0
        self.result = False

        self.window = tk.Toplevel(parent)
        self.window.title("Şüpheli PDF inceleme")
        self.window.geometry("760x560")
        self.window.minsize(650, 480)
        self.window.transient(parent)
        self.window.grab_set()
        self.window.protocol("WM_DELETE_WINDOW", self._cancel)

        self.counter_var = tk.StringVar()
        self.fields: dict[str, tk.StringVar] = {
            "pdf": tk.StringVar(),
            "rows": tk.StringVar(),
            "reference": tk.StringVar(),
            "date": tk.StringVar(),
            "number_check": tk.StringVar(),
            "date_check": tk.StringVar(),
        }
        self.reason_text: tk.Text

        self._build()
        self._show_current()

    def _build(self) -> None:
        container = ttk.Frame(self.window, padding=16)
        container.pack(fill="both", expand=True)
        container.columnconfigure(1, weight=1)
        container.rowconfigure(7, weight=1)

        ttk.Label(container, textvariable=self.counter_var, font=("Segoe UI", 11, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 12)
        )
        labels = [
            ("PDF adı", "pdf"),
            ("Excel satırı", "rows"),
            ("Planlanan MDT", "reference"),
            ("Excel tarihi", "date"),
            ("PDF numara kontrolü", "number_check"),
            ("Tarih kontrolü", "date_check"),
        ]
        for row, (label, key) in enumerate(labels, start=1):
            ttk.Label(container, text=f"{label}:").grid(row=row, column=0, sticky="nw", padx=(0, 12), pady=4)
            ttk.Label(container, textvariable=self.fields[key], wraplength=540).grid(
                row=row, column=1, sticky="nw", pady=4
            )

        ttk.Label(container, text="Şüphe sebebi:").grid(row=7, column=0, sticky="nw", padx=(0, 12), pady=4)
        self.reason_text = tk.Text(container, height=5, width=70, wrap="word", state="disabled")
        self.reason_text.grid(row=7, column=1, sticky="nsew", pady=4)

        buttons = ttk.Frame(container)
        buttons.grid(row=8, column=0, columnspan=2, sticky="e", pady=(16, 0))
        ttk.Button(buttons, text="ATLA", command=self._skip).pack(side="left", padx=(0, 8))
        ttk.Button(buttons, text="ONAYLA VE UYGULA", command=self._approve).pack(side="left")

    def _show_current(self) -> None:
        if self.index >= len(self.items):
            self.result = True
            self.window.destroy()
            return

        item = self.items[self.index]
        self.counter_var.set(f"Şüpheli kayıt {self.index + 1}/{len(self.items)}")
        self.fields["pdf"].set(item.pdf.path.name)
        self.fields["rows"].set(item.excel_rows)
        self.fields["reference"].set(item.target_filename or item.new_reference or "-")
        self.fields["date"].set(item.excel_date or "-")
        self.fields["number_check"].set(item.pdf_number_check or "-")
        self.fields["date_check"].set(item.date_check or "-")

        self.reason_text.configure(state="normal")
        self.reason_text.delete("1.0", "end")
        self.reason_text.insert("1.0", " | ".join(item.suspicion_reasons) or "-")
        self.reason_text.configure(state="disabled")

    def _approve(self) -> None:
        self.items[self.index].manual_decision = "ONAY"
        self.index += 1
        self._show_current()

    def _skip(self) -> None:
        self.items[self.index].manual_decision = "ATLA"
        self.index += 1
        self._show_current()

    def _cancel(self) -> None:
        self.result = False
        self.window.destroy()


def review_suspicious(parent: tk.Tk, items: list[PlanItem]) -> bool:
    dialog = SuspiciousReviewDialog(parent, items)
    parent.wait_window(dialog.window)
    return dialog.result


class AmountDateCandidateDialog:
    def __init__(self, parent: tk.Tk, items: list[PlanItem]):
        self.items = items
        self.index = 0
        self.result = False
        self.window = tk.Toplevel(parent)
        self.window.title("Kesin eşleşme adayları")
        self.window.geometry("1580x560")
        self.window.minsize(1050, 480)
        self.window.transient(parent)
        self.window.grab_set()
        self.window.protocol("WM_DELETE_WINDOW", self._cancel)
        self.counter = tk.StringVar()
        ttk.Label(self.window, textvariable=self.counter, padding=10).pack(anchor="w")
        table_frame = ttk.Frame(self.window)
        table_frame.pack(fill="both", expand=True, padx=10)
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)
        columns = (
            "sheet", "row", "excel_invoice", "pdf_invoice", "excel_date", "pdf_date",
            "excel_amount", "pdf_amount", "excel_account", "pdf_account", "reference",
        )
        self.tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings",
            selectmode="extended",
        )
        headings = {
            "sheet": "Sheet", "row": "Excel Satırı", "excel_invoice": "Excel Fatura No",
            "pdf_invoice": "PDF Fatura No", "excel_date": "Excel Tarih", "pdf_date": "PDF Tarih",
            "excel_amount": "Excel Tutar", "pdf_amount": "PDF'de Eşleşen Tutar",
            "excel_account": "Excel Hesap Adı", "pdf_account": "PDF Hesap Adı",
            "reference": "Mevcut Referans",
        }
        widths = {
            "sheet": 130, "row": 90, "excel_invoice": 190, "pdf_invoice": 190,
            "excel_date": 110, "pdf_date": 130, "excel_amount": 140, "pdf_amount": 170,
            "excel_account": 230, "pdf_account": 230, "reference": 180,
        }
        for key in columns:
            self.tree.heading(key, text=headings[key])
            self.tree.column(key, width=widths[key], anchor="w")
        self.tree.grid(row=0, column=0, sticky="nsew")
        vertical = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        horizontal.grid(row=1, column=0, sticky="ew")
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        buttons = ttk.Frame(self.window, padding=10)
        buttons.pack(fill="x")
        ttk.Button(buttons, text="T\u00dcM UYGUNLARI SE\u00c7", command=self._select_all_eligible).pack(side="left", padx=(0, 8))
        ttk.Button(buttons, text="T\u00dcM\u00dcN\u00dc SE\u00c7\u0130M\u0130 KALDIR", command=self._clear_selection).pack(side="left")
        ttk.Button(buttons, text="ATLA", command=self._skip).pack(side="right", padx=(8, 0))
        ttk.Button(buttons, text="SE\u00c7\u0130LEN\u0130 KULLAN", command=self._choose).pack(side="right")
        self.tree.bind("<Double-1>", self._double_click_candidate)
        self.window.bind("<Return>", lambda _event: self._choose())
        self._show_current()

    def _double_click_candidate(self, event):
        row_id = self.tree.identify_row(event.y)
        if row_id:
            self.tree.selection_set(row_id)
            self.tree.focus(row_id)
            self._choose()
        return "break"

    def _show_current(self):
        if self.index >= len(self.items):
            self.result = True
            self.window.destroy()
            return
        item = self.items[self.index]
        self.counter.set(
            f"Aday se\u00e7imi {self.index + 1}/{len(self.items)} \u2014 PDF: {item.pdf.path.name}"
            f" \u2014 Y\u00f6ntem: {item.match_method or '-'}"
        )
        for child in self.tree.get_children():
            self.tree.delete(child)
        for position, row in enumerate(item.amount_date_candidates):
            self.tree.insert("", "end", iid=str(position), values=(
                row.sheet_name,
                row.row_number,
                row.excel_invoice_number or row.invoice_number or "-",
                item.pdf_invoice_number or "-",
                format_date(row.excel_date),
                item.pdf_date or "-",
                format_amount(normalize_amount(row.expected_amount)) or "-",
                row.matched_pdf_amount or item.found_pdf_amount or "-",
                row.account_name or "-",
                item.pdf_account_name or "-",
                row.reference or "-",
            ))
        children = self.tree.get_children()
        filename_collision = item.match_source in {"DOSYA ADI", "PDF İÇERİĞİ"} and item.status == "ADAY SE\u00c7\u0130M\u0130 BEKL\u0130YOR"
        if children and not filename_collision:
            self.tree.selection_set(children[0])
            self.tree.focus(children[0])

    def _select_all_eligible(self):
        item = self.items[self.index]
        candidates = item.amount_date_candidates
        if not candidates:
            return
        if item.match_source in {"DOSYA ADI", "PDF İÇERİĞİ"}:
            try:
                pdf_dates = extract_invoice_dates(read_pdf_text(item.pdf.path))
            except Exception:
                pdf_dates = set()
            matched_number = (
                item.pdf.invoice_number if item.match_source == "DOSYA ADI"
                else item.pdf_content_invoice_number
            )
            eligible = [
                row for row in candidates if normalize_date(row.excel_date) in pdf_dates
            ]
            if not eligible or (len(eligible) > 1 and _filename_match_is_ambiguous(eligible, matched_number)):
                messagebox.showinfo(
                    "Aday seçimi",
                    "Aynı faturaya ait numara ve tarih eşleşen satırları elle seçin.",
                    parent=self.window,
                )
                return
            eligible_keys = {(row.sheet_name, row.row_number) for row in eligible}
            self.tree.selection_set(*(
                str(position) for position, row in enumerate(candidates)
                if (row.sheet_name, row.row_number) in eligible_keys
            ))
            return
        try:
            text = read_pdf_text(item.pdf.path)
        except Exception:
            messagebox.showinfo("Aday seçimi", "PDF tarihi ve tutarları doğrulanamadı; adayları elle seçin.", parent=self.window)
            return

        pdf_amounts = {abs(amount) for amount in preferred_amounts(text)}
        pdf_dates = extract_invoice_dates(text)
        invoice_values = {str(row.sort_value or "").strip() for row in candidates}
        all_rows_match = all(
            str(row.sort_value or "").strip()
            and (amount := normalize_amount(row.expected_amount)) is not None
            and abs(amount) in pdf_amounts
            and normalize_date(row.excel_date) in pdf_dates
            for row in candidates
        )
        if not all_rows_match or len(invoice_values) != 1:
            messagebox.showinfo(
                "Aday seçimi",
                "Tüm adayların H değeri aynı ve her satırın tarih/tutarı PDF ile tam eşleşmiyor. Adayları elle seçin.",
                parent=self.window,
            )
            return
        self.tree.selection_set(*self.tree.get_children())

    def _clear_selection(self):
        selected = self.tree.selection()
        if selected:
            self.tree.selection_remove(*selected)
    def _choose(self):
        selection = self.tree.selection()
        if not selection:
            return
        item = self.items[self.index]
        selected_rows = [item.amount_date_candidates[int(position)] for position in selection]
        is_filename_match = item.match_source in {"DOSYA ADI", "PDF İÇERİĞİ"}
        if is_filename_match and len({row.sheet_name for row in selected_rows}) > 1:
            messagebox.showwarning("Aday se\u00e7imi", "Tek MDT referans\u0131 i\u00e7in sat\u0131rlar ayn\u0131 sheet i\u00e7inde se\u00e7ilmelidir.", parent=self.window)
            return
        try:
            pdf_amounts = set(preferred_amounts(read_pdf_text(item.pdf.path)))
        except Exception:
            pdf_amounts = set()
        selected_amounts_match = all(
            (amount := normalize_amount(row.expected_amount)) is not None and amount in pdf_amounts
            for row in selected_rows
        )
        item.occurrences = selected_rows
        item.sheet = selected_rows[0].sheet_name
        item.excel_invoice_number = " / ".join(dict.fromkeys(
            row.excel_invoice_number or row.invoice_number
            for row in selected_rows if row.excel_invoice_number or row.invoice_number
        ))
        item.excel_account_name = " / ".join(dict.fromkeys(
            row.account_name for row in selected_rows if row.account_name
        ))
        existing_references = {row.reference for row in selected_rows if row.reference}
        item.old_reference = ", ".join(sorted(existing_references))
        if len(existing_references) > 1:
            item.status = "REFERANS \u00c7AKI\u015eMASI"
            item.detail = "Se\u00e7ilen sat\u0131rlarda farkl\u0131 mevcut referanslar var; otomatik uygulama yap\u0131lmad\u0131"
            item.new_reference = ""
        else:
            existing_reference = next(iter(existing_references), "")
            # New MDT numbers are assigned after all candidate decisions are known.
            item.new_reference = existing_reference
            is_account_only = item.match_method.startswith("HESAP ADI ADAYI")
            if is_filename_match:
                item.status = "MEVCUT REF" if existing_reference else "E\u015eLE\u015eT\u0130"
                item.detail = "Kullanıcı PDF numarası adaylarını seçti; numara ve tarih kontrolleri çalıştırıldı"
                validate_item(item)
                item.manual_decision = "SE\u00c7\u0130LD\u0130"
            else:
                item.status = "MANUEL E\u015eLE\u015eME - HESAP ADI" if is_account_only else "KES\u0130N E\u015eLE\u015eME - TUTAR + TAR\u0130H"
                item.verification_status = "KULLANICI SE\u00c7T\u0130"
                item.suspicion_reasons = []
                item.pdf_number_check = "FALLBACK"
                item.date_check = "KULLANICI ONAYI GEREKL\u0130" if is_account_only else "DO\u011eRULANDI"
                item.amount_check = "KULLANICI ONAYI GEREKL\u0130" if is_account_only else ("TAM E\u015eLE\u015eME" if selected_amounts_match else "KULLANICI ONAYI")
                item.manual_decision = "SE\u00c7\u0130LD\u0130"
                item.detail = (
                    "Kullan\u0131c\u0131 PDF firma ad\u0131 benzerli\u011fine dayanarak Excel sat\u0131r\u0131n\u0131 se\u00e7ti; APPLY \u00f6ncesi g\u00f6zden ge\u00e7irin"
                    if is_account_only else
                    f"Kullan\u0131c\u0131 {len(selected_rows)} tutar + tarih aday\u0131n\u0131 ayn\u0131 PDF i\u00e7in se\u00e7ti"
                )
            target = item.target_path
            if target is not None and target.resolve() != item.pdf.path.resolve() and target.exists():
                item.status = "DOSYA ADI \u00c7AKI\u015eMASI"
                item.detail = f"Hedef dosya zaten var: {target.name}"
        item.excel_date = " / ".join(dict.fromkeys(format_date(row.excel_date) for row in selected_rows))
        item.excel_amount = " / ".join(
            format_amount(normalize_amount(row.expected_amount)) for row in selected_rows
        )
        self.index += 1
        self._show_current()

    def _skip(self):
        self.items[self.index].status = "ATLANDI"
        self.items[self.index].manual_decision = "ATLA"
        self.index += 1
        self._show_current()

    def _cancel(self):
        self.result = False
        self.window.destroy()


def review_amount_date_candidates(parent: tk.Tk, items: list[PlanItem]) -> bool:
    dialog = AmountDateCandidateDialog(parent, items)
    parent.wait_window(dialog.window)
    return dialog.result
