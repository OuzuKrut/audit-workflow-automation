#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""OCR'siz sigorta PDF referanslama + Excel çıktısı.

Windows arayüzü: python sigorta_referans_v4.py
Komut satırı: python sigorta_referans_v4.py --source ZIPP.zip --reference mevcut.pdf --out SONUCLAR
Manuel başlangıç: --start 3 (mevcut referansların sonrakinden düşük olamaz).

Orijinal dosyalar asla taşınmaz, silinmez veya değiştirilmez.
"""
from __future__ import annotations

import argparse
from collections import Counter
from contextlib import contextmanager
from datetime import datetime
from hashlib import sha256
import json
import os
from pathlib import Path
import queue
import re
import shutil
import sys
from tempfile import TemporaryDirectory
import threading
import traceback
import unicodedata
import zipfile

import fitz  # PDF metin katmanı okuyucu; OCR fonksiyonu kullanılmıyor.
from mini_excel import Workbook, SpreadsheetFile
from sigorta_ozel_v3 import parse, dateobj

PREFIX = 'POL.MT.'
# Örn: POL.MT.001, POL . MT . 002; sadece seçilebilir metinde arar.
REF_REGEX = re.compile(r'(?<![A-Z0-9])POL\s*\.\s*MT\s*\.\s*0*(\d{1,9})(?!\d)', re.IGNORECASE)
REF_NAME_REGEX = re.compile(r'^POL\s*\.\s*MT\s*\.\s*0*(\d{1,9})(?=\b|\s|[-_])', re.IGNORECASE)
SKIP_TYPES = {'TÜR KONTROLÜ', 'DİĞER SİGORTA', 'BELİRLENEMEDİ', ''}


def existing_references(pdf_path: Path | None):
    """Çok sayfalı referans PDF'ini OCR olmadan inceler; (numaralar, uyarı)."""
    if not pdf_path:
        return set(), 'Referans PDF seçilmedi.'
    numbers, text_chars = set(), 0
    with fitz.open(pdf_path) as doc:
        if doc.needs_pass:
            raise ValueError(f'Referans PDF parola korumalı: {pdf_path.name}')
        for page in doc:
            content = page.get_text('text', sort=True)
            text_chars += len(content.strip())
            numbers.update(int(match) for match in REF_REGEX.findall(content))
    if numbers:
        return numbers, f'{len(numbers)} farklı mevcut POL.MT kodu okundu; en büyük numara {max(numbers):03d}.'
    if not text_chars:
        return numbers, 'UYARI: Seçilen referans PDF tamamen görüntü olabilir. OCR kullanılmadı, kod okunamadı.'
    return numbers, 'UYARI: Seçilen referans PDF metninde POL.MT.### kodu bulunamadı.'


def hash_file(path: Path) -> str:
    h = sha256()
    with path.open('rb') as f:
        for block in iter(lambda: f.read(1024 * 1024), b''):
            h.update(block)
    return h.hexdigest()


def safe_filename(original: str, max_stem=125) -> str:
    stem = Path(original).stem
    stem = re.sub(r'(?i)^POL\s*\.\s*MT\s*\.\s*0*\d+\s*[-_ ]*', '', stem)
    stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', stem)
    stem = re.sub(r'\s+', ' ', stem).strip(' ._') or 'police'
    return stem[:max_stem].rstrip(' .') + '.pdf'


@contextmanager
def input_pdfs(source: Path):
    """Kaynak: klasör / tek PDF / ZIP; ZIP güvenle geçici klasöre açılır."""
    if source.is_dir():
        files = sorted((p, str(p.relative_to(source))) for p in source.rglob('*') if p.is_file() and p.suffix.lower() == '.pdf')
        yield sorted(files, key=lambda x: x[1].casefold())
        return
    if source.suffix.lower() == '.pdf':
        yield [(source, source.name)]
        return
    if source.suffix.lower() != '.zip':
        raise ValueError('Kaynak olarak PDF, ZIP veya PDF klasörü seçilmeli.')
    with TemporaryDirectory(prefix='sigorta_ref_') as tmp:
        root = Path(tmp)
        result = []
        with zipfile.ZipFile(source) as z:
            members = [x for x in z.infolist() if not x.is_dir() and x.filename.lower().endswith('.pdf')]
            if len(members) > 10000:
                raise ValueError('ZIP içinde 10.000 üzeri PDF var; güvenlik için işlem durduruldu.')
            if sum(x.file_size for x in members) > 2 * 1024**3:
                raise ValueError('ZIP açılmış boyutu 2 GB üzeri; güvenlik için işlem durduruldu.')
            for i, info in enumerate(members, 1):
                # ZIP içindeki ../ ve mutlak yol adları dosya sistemine geçirilmez.
                if info.file_size > 250 * 1024**2:
                    raise ValueError(f'PDF güvenli boyut sınırını aşıyor: {info.filename}')
                name = Path(info.filename.replace('\\', '/')).name
                if not name or Path(name).suffix.lower() != '.pdf':
                    continue
                f = root / f'{i:05d}' / name
                f.parent.mkdir(parents=True, exist_ok=True)
                with z.open(info) as src, f.open('wb') as dest:
                    shutil.copyfileobj(src, dest, length=1024 * 1024)
                result.append((f, info.filename))
        yield sorted(result, key=lambda x: x[1].casefold())


def get_manifest(out: Path):
    p = out / 'referans_kayitlari.json'
    if not p.exists():
        return []
    try:
        contents = json.loads(p.read_text(encoding='utf-8'))
        return contents['records'] if isinstance(contents, dict) else []
    except (ValueError, OSError, KeyError):
        raise ValueError('Önceki referans_kayitlari.json okunamadı; tekrar çalıştırmadan önce kontrol edin.')


def previously_used(out: Path, manifest):
    n = set()
    for rec in manifest:
        if rec.get('ref_number'):
            n.add(int(rec['ref_number']))
    if out.exists():
        for f in out.rglob('*'):
            if f.is_file() and f.suffix.lower() == '.pdf':
                match = REF_NAME_REGEX.match(f.name)
                if match:
                    n.add(int(match.group(1)))
    return n


def prepare(source: Path, reference: Path | None, out: Path, start: int | None, notify=None):
    """Ön inceleme; kopyalama yapmaz. Dönüş için ZIP geçici dosyaları kullanılmaz."""
    existing, warning = existing_references(reference)
    if start is not None and start < 1:
        raise ValueError('Başlangıç numarası en az 1 olmalıdır.')
    manifest = get_manifest(out)
    taken = set(existing) | previously_used(out, manifest)
    previous = {f"{x.get('source_path')}|{x.get('sha256')}": x for x in manifest if x.get('reference')}
    with input_pdfs(source) as files:
        if not files:
            raise ValueError('Kaynak içinde PDF bulunamadı.')
        # ZIP veya klasörde seçilen referans PDF varsa, onu sigorta poliçesi olarak işleme alma.
        files = [(p,n) for p,n in files if not reference or p.resolve() != reference.resolve()]
        if not files:
            raise ValueError('Referans PDF dışında işlenecek poliçe PDF bulunamadı.')
        data = []
        for idx, (file, name) in enumerate(files, 1):
            try:
                record = parse(file)
            except Exception as e:
                record = {'Dosya': name, 'Tür': None, 'Belge': 'BELİRLENEMEDİ', 'Poliçe No': None,
                          'Plaka': None, 'Başlangıç': None, 'Bitiş': None, 'Prim': None,
                          'Para Birimi': None, 'Kontrol': 'PDF OKUNAMADI', 'Not': str(e),
                          'Prim Etiketi': None, 'Kanıt': None}
            record['Kaynak Tam Ad'] = name
            record['Source SHA256'] = hash_file(file)
            record['Kaynak Geçici'] = str(file)
            record['Kayıt Anahtarı'] = f"{name}|{record['Source SHA256']}"
            data.append(record)
            if notify and (idx == 1 or idx % 10 == 0 or idx == len(files)):
                notify(f'Okunan PDF: {idx}/{len(files)}')
        # Yeni kodlar 001/002 mevcutsa 003...; ayrıca önceki çıktı numaraları korunur.
        minimum = max(taken, default=0) + 1
        if start is not None and start < minimum:
            warning += f' Kod çakışmaması için {start:03d} yerine en az {minimum:03d} kullanılacak.'
        next_no = max(minimum, start or 1)
        # Başka kaynaktan, önceden referanslı PDF adlarını da koru ve yeni kod verme.
        known_in_sources = set()
        for r in data:
            m = REF_NAME_REGEX.match(Path(r['Kaynak Tam Ad']).name)
            if m:
                known_in_sources.add(int(m.group(1)))
        taken |= known_in_sources
        next_no = max(next_no, max(taken, default=0) + 1)
        for r in data:
            r['Yeni Ref'] = None
            r['Yeni Dosya'] = None
            r['Referans Durumu'] = 'REFERANSSIZ'
            typ = (r.get('Tür') or '').strip()
            if not typ or typ in SKIP_TYPES:
                r['Referans Nedeni'] = 'Sigorta türü okunamadı; OCR yapılmadı, kod ayrılmadı.'
                continue
            oldname = Path(r['Kaynak Tam Ad']).name
            oldmatch = REF_NAME_REGEX.match(oldname)
            prior = previous.get(r['Kayıt Anahtarı'])
            if prior and (out / prior.get('relative_output', '')).exists():
                num = int(prior['ref_number'])
                r['Yeni Ref'] = prior['reference']
                r['Yeni Dosya'] = prior['relative_output']
                r['Referans Durumu'] = 'ÖNCEDEN REFERANSLANDI'
                r['Referans Nedeni'] = 'Aynı dosya SHA256 ile daha önce işlenmiş; eski kod korundu.'
            elif oldmatch:
                no = int(oldmatch.group(1))
                r['Yeni Ref'] = f'{PREFIX}{no:03d}'
                r['Yeni Dosya'] = f'REFERANSLI_PDFLER/{oldname}'
                r['Referans Durumu'] = 'MEVCUT REFERANS'
                r['Referans Nedeni'] = 'Kaynak PDF zaten POL.MT koduyla adlandırılmış, numarası korundu.'
            else:
                while next_no in taken:
                    next_no += 1
                r['Yeni Ref'] = f'{PREFIX}{next_no:03d}'
                r['Yeni Dosya'] = f'REFERANSLI_PDFLER/{r["Yeni Ref"]} - {safe_filename(oldname)}'
                r['Referans Durumu'] = 'YENİ REFERANS'
                r['Referans Nedeni'] = 'Poliçe türü metin katmanından okundu, yeni referans verildi.'
                taken.add(next_no)
                next_no += 1
        summary = Counter(r['Referans Durumu'] for r in data)
        return data, warning, summary


def create_workbook(records, output_path, reference_note):
    """Ekrandaki sigorta listesinin ilk sütununa POL.MT kodu ekler."""
    wb = Workbook.create()
    sh = wb.worksheets.add('EXCEL AKTARIM')
    heads = ['REFERANS', 'SİGORTA TÜRÜ', 'POLİÇE NO', 'SİGORTALANAN', 'KASKO BEDELİ',
             'EMTİA SEVKİYAT (TL)', 'BİNA (USD)', 'DEMİRBAŞ (USD)', 'MAKİNA (USD)',
             'EMTİA (USD)', 'KASA (USD)', 'BA. TARİHİ', 'BİT.TARİHİ', 'TEMİNAT TUT',
             'Döviz Cinsi', 'SİGORTA TUT.', 'KAYNAK PDF', 'YENİ PDF', 'KONTROL DURUMU']
    sh.get_range('A1:S1').values = [heads]
    sh.get_range('A1:S1').format = {
        'fill': '#16324A', 'font': {'bold': True, 'color': '#FFFFFF'},
        'row_height': 36, 'wrap_text': True, 'horizontal_alignment': 'center'
    }
    good = [r for r in records if r['Yeni Ref']]
    vals = []
    for r in good:
        vals.append([r['Yeni Ref'], r['Tür'], r['Poliçe No'], r['Plaka'], None,
                     None, None, None, None, None, None,
                     dateobj(r['Başlangıç']), dateobj(r['Bitiş']), None,
                     r['Para Birimi'], r['Prim'], r['Kaynak Tam Ad'], r['Yeni Dosya'],
                     r['Kontrol']])
    if vals:
        sh.get_range(f'A2:S{len(vals)+1}').values = vals
        sh.get_range(f'L2:M{len(vals)+1}').set_number_format('dd.mm.yyyy')
        sh.get_range(f'P2:P{len(vals)+1}').set_number_format('#,##0.00')
        sh.get_range(f'A2:S{len(vals)+1}').format.row_height = 22
        for i, r in enumerate(good, 2):
            if r['Kontrol'] != 'OTOMATİK ADAY':
                sh.get_range(f'S{i}').format.fill = '#FDE68A'
        sh.tables.add(f'A1:S{len(vals)+1}', True, 'ReferansliPoliceler')
    widths = [18, 37, 21, 19, 20, 22, 17, 18, 17, 17, 16, 17, 17, 18, 17, 19, 48, 65, 26]
    for i, w in enumerate(widths):
        sh.get_range_by_indexes(0, i, 1, 1).format.column_width = w
    sh.freeze_panes.freeze_rows(1)

    controls = wb.worksheets.add('REFERANSSIZ KONTROL')
    ctr_header = ['KAYNAK PDF', 'SİGORTA TÜRÜ', 'SORUN / NEDEN', 'METİN DURUMU', 'REFERANS']
    controls.get_range('A1:E1').values = [ctr_header]
    controls.get_range('A1:E1').format = {'fill': '#923A3A', 'font': {'bold': True, 'color': '#FFFFFF'}, 'row_height': 32}
    bad = [r for r in records if not r['Yeni Ref']]
    if bad:
        controls.get_range(f'A2:E{len(bad)+1}').values = [
            [r['Kaynak Tam Ad'], r['Tür'], r['Referans Nedeni'], r['Kontrol'], None]
            for r in bad
        ]
    for c, w in zip('ABCDE', [60, 40, 80, 33, 23]):
        controls.get_range(f'{c}:{c}').format.column_width = w
    controls.freeze_panes.freeze_rows(1)

    detail = wb.worksheets.add('İZLEME VE KANIT')
    dh = ['REFERANS', 'BELGE TİPİ', 'KAYNAK PDF', 'YENİ DOSYA', 'REFERANS DURUMU',
          'OKUNAN PRİM ETİKETİ', 'PRİM KANIT SATIRI', 'KONTROL AÇIKLAMASI', 'SHA256']
    detail.get_range('A1:I1').values = [dh]
    detail.get_range('A1:I1').format = {'fill': '#16324A', 'font': {'bold': True, 'color': '#FFFFFF'}, 'row_height': 34}
    if records:
        detail.get_range(f'A2:I{len(records)+1}').values = [[
            r.get('Yeni Ref'), r.get('Belge'), r['Kaynak Tam Ad'], r.get('Yeni Dosya'),
            r['Referans Durumu'], r.get('Prim Etiketi'), r.get('Kanıt'),
            r.get('Not'), r.get('Source SHA256')]
            for r in records]
    for c, w in zip('ABCDEFGHI', [20, 22, 55, 62, 27, 36, 68, 70, 68]):
        detail.get_range(f'{c}:{c}').format.column_width = w
    detail.freeze_panes.freeze_rows(1)

    meta = wb.worksheets.add('ÖZET')
    cnt = Counter(r['Referans Durumu'] for r in records)
    meta.get_range('A1:B11').values = [
        ['REFERANSLAMA RAPORU', 'DEĞER'],
        ['Toplam incelenen PDF', len(records)],
        ['Yeni referans atanan', cnt['YENİ REFERANS']],
        ['Aynı kodla devam edilen', cnt['ÖNCEDEN REFERANSLANDI'] + cnt['MEVCUT REFERANS']],
        ['Tür okunamadı - REFERANSSIZ', cnt['REFERANSSIZ']],
        ['İlk yeni referans', next((r['Yeni Ref'] for r in records if r['Referans Durumu'] == 'YENİ REFERANS'), None)],
        ['Son yeni referans', next((r['Yeni Ref'] for r in reversed(records) if r['Referans Durumu'] == 'YENİ REFERANS'), None)],
        ['Referans PDF taraması', reference_note],
        ['OCR politikası', 'KESİNLİKLE KULLANILMAZ'],
        ['Orijinal dosyalar', 'YERİNDE KALIR, yeni PDF kopyaları oluşturulur'],
        ['Eksik alanlar', 'Asla sıfırla doldurulmaz; boş ve kontrolde kalır'],
    ]
    meta.get_range('A1:B1').format = {'fill': '#16324A', 'font': {'bold': True, 'color': '#FFFFFF'}, 'row_height': 30}
    meta.get_range('A:A').format.column_width = 40
    meta.get_range('B:B').format.column_width = 110
    SpreadsheetFile.export_xlsx(wb).save(str(output_path))


def run(source, reference, out, start=None, dry_run=False, notify=None):
    source = Path(source).expanduser().resolve()
    out = Path(out).expanduser().resolve()
    reference = Path(reference).expanduser().resolve() if reference else None
    if not source.exists():
        raise FileNotFoundError(f'Kaynak bulunamadı: {source}')
    if reference and not reference.is_file():
        raise FileNotFoundError(f'Referans PDF bulunamadı: {reference}')
    if reference and reference.suffix.lower() != '.pdf':
        raise ValueError('Referans dosyası PDF olmalı.')
    if source.is_dir() and (out == source or source in out.parents):
        # Sonuç klasörünün tekrar giriş olarak taranmasını önle.
        raise ValueError('Sonuç klasörü giriş PDF klasörünün altında olamaz. Başka bir konum seçin.')
    with input_pdfs(source) as files:
        if reference and source == reference and len(files) == 1:
            raise ValueError('Tek poliçenizle referans PDF aynı dosya; referans PDF yerine ayrı belge seçin veya boş bırakın.')
    records, note, counts = prepare(source, reference, out, start, notify)
    if dry_run:
        return records, note, counts
    out.mkdir(parents=True, exist_ok=True)
    target_good = out / 'REFERANSLI_PDFLER'
    target_bad = out / 'REFERANSSIZ_KONTROL'
    target_good.mkdir(exist_ok=True)
    target_bad.mkdir(exist_ok=True)
    manifest = get_manifest(out)
    known = {(x.get('source_path'), x.get('sha256')) for x in manifest}
    added = 0
    # Input ZIP temporary directory is only valid inside this context: reopen source and verify filenames.
    with input_pdfs(source) as files:
        files = [(p,n) for p,n in files if not reference or p.resolve() != reference.resolve()]
        if len(files) != len(records):
            raise RuntimeError('Kaynak PDF listesi işlem sırasında değişti; yeniden başlatın.')
        for idx, ((p, name), r) in enumerate(zip(files, records), 1):
            if r['Kaynak Tam Ad'] != name or hash_file(p) != r['Source SHA256']:
                raise RuntimeError('PDF verisi ilk taramadan sonra değişmiş. Güvenlik için durduruldu.')
            if r.get('Yeni Ref'):
                rel = Path(r['Yeni Dosya'])
                dest = out / rel
                dest.parent.mkdir(parents=True, exist_ok=True)
                if dest.exists():
                    if hash_file(dest) != r['Source SHA256']:
                        raise FileExistsError(f'Aynı isimde farklı içerik var; üzerine yazılmaz: {dest}')
                else:
                    shutil.copy2(p, dest)
                if (name, r['Source SHA256']) not in known:
                    manifest.append({
                        'source_path': name, 'sha256': r['Source SHA256'],
                        'ref_number': int(r['Yeni Ref'].split('.')[-1]),
                        'reference': r['Yeni Ref'], 'relative_output': r['Yeni Dosya'],
                        'type': r['Tür'], 'time': datetime.now().isoformat(timespec='seconds'),
                    })
                    known.add((name, r['Source SHA256']))
            else:
                # Bu klasördeki PDF isimlerinde POL.MT kodu YOKTUR.
                plain = safe_filename(name)
                dest = target_bad / plain
                if dest.exists() and hash_file(dest) != r['Source SHA256']:
                    dest = target_bad / f'{p.stem[:70]}_{r["Source SHA256"][:8]}.pdf'
                if not dest.exists():
                    shutil.copy2(p, dest)
            if notify and (idx == 1 or idx % 10 == 0 or idx == len(records)):
                notify(f'Kopyalanan PDF: {idx}/{len(records)}')
        if notify:
            notify('Excel raporu hazırlanıyor...')
        create_workbook(records, out / 'Sigorta_POL_MT_Referansli_Excel.xlsx', note)
    manifest_path = out / 'referans_kayitlari.json'
    tmp_path = out / 'referans_kayitlari.json.tmp'
    tmp_path.write_text(json.dumps({'version': 1, 'records': manifest}, ensure_ascii=False, indent=2), encoding='utf-8')
    tmp_path.replace(manifest_path)
    return records, note, counts


def main_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    root = tk.Tk()
    root.title('POL.MT | OCR\'siz Sigorta Referanslayıcı')
    root.geometry('880x640')
    root.minsize(760, 540)
    base = ttk.Frame(root, padding=18)
    base.pack(fill='both', expand=True)
    ttk.Label(base, text='Sigorta Poliçesi Referanslayıcı', font=('Segoe UI', 18, 'bold')).pack(anchor='w')
    ttk.Label(base, text='Mevcut PDF kodlarını oku → uygun poliçeleri sırala → PDF adını değiştir → Excel ilk sütununa yaz', wraplength=820).pack(anchor='w', pady=(0, 18))

    source_var = tk.StringVar()
    ref_var = tk.StringVar()
    dest_var = tk.StringVar(value=str((Path.cwd() / 'SIGORTA_SONUCLAR').resolve()))
    start_var = tk.StringVar()

    def field(label, variable, actions):
        ttk.Label(base, text=label, font=('Segoe UI', 10, 'bold')).pack(anchor='w', pady=(9, 3))
        line = ttk.Frame(base)
        line.pack(fill='x')
        ttk.Entry(line, textvariable=variable).pack(side='left', fill='x', expand=True)
        for name, cb in actions:
            ttk.Button(line, text=name, command=cb).pack(side='left', padx=(7,0))
    field('1) Poliçe kaynağı (ZIP / PDF / PDF klasörü)', source_var, [
        ('ZIP / PDF seç', lambda: source_var.set(filedialog.askopenfilename(filetypes=[('PDF veya ZIP', '*.pdf *.PDF *.zip *.ZIP'), ('Tüm dosyalar','*.*')]) or source_var.get())),
        ('Klasör seç', lambda: source_var.set(filedialog.askdirectory() or source_var.get())),
    ])
    field('2) POL.MT.001, POL.MT.002 gibi mevcut kodları içeren PDF (isteğe bağlı)', ref_var, [
        ('Referans PDF seç', lambda: ref_var.set(filedialog.askopenfilename(filetypes=[('PDF', '*.pdf *.PDF')]) or ref_var.get())),
        ('Temizle', lambda: ref_var.set('')),
    ])
    field('3) Kopyaların ve Excel raporunun kaydedileceği klasör', dest_var, [
        ('Klasör seç', lambda: dest_var.set(filedialog.askdirectory() or dest_var.get())),
    ])
    ttk.Label(base, text='4) Elle başlangıç numarası (boş = PDF kodlarından sonra devam)', font=('Segoe UI', 10, 'bold')).pack(anchor='w', pady=(12, 3))
    ttk.Entry(base, textvariable=start_var, width=16).pack(anchor='w')

    ttk.Label(base, text='TÜRÜ BELİRLENEMEYEN PDF’LERE REFERANS VERİLMEZ  •  OCR ASLA KULLANILMAZ  •  ORİJİNALLER DEĞİŞMEZ', foreground='#915C1C', wraplength=800).pack(anchor='w', pady=(14,6))
    pane = ttk.Frame(base)
    pane.pack(fill='x', pady=(7, 5))
    progress = ttk.Progressbar(base, mode='indeterminate')
    progress.pack(fill='x', pady=6)
    output_box = tk.Text(base, height=8, state='disabled', wrap='word')
    output_box.pack(fill='both', expand=True)
    msgs = queue.Queue()
    def show(msg):
        output_box.configure(state='normal')
        output_box.insert('end', str(msg) + '\n')
        output_box.see('end')
        output_box.configure(state='disabled')
    def worker(dry_run, source_path, reference_path, target_path, start):
        try:
            rows, note, count = run(source_path, reference_path,
                                    target_path, start=start, dry_run=dry_run,
                                    notify=lambda m: msgs.put(('status',m)))
            codes = [r['Yeni Ref'] for r in rows if r['Referans Durumu'] == 'YENİ REFERANS']
            report = (f'İncelenen PDF: {len(rows)}\n'
                      f'Yeni referans: {count["YENİ REFERANS"]} | Önceden mevcut: '
                      f'{count["ÖNCEDEN REFERANSLANDI"] + count["MEVCUT REFERANS"]} | '
                      f'Türü bulunamayan: {count["REFERANSSIZ"]}\n'
                      f'Yeni referanslar: {codes[0] if codes else "-"} → {codes[-1] if codes else "-"}\n'
                      f'Referans PDF: {note}\n'
                      + ('ÖNİZLEME: Henüz dosya kopyalanmadı.' if dry_run else f'Kaydedildi: {target_path}'))
            msgs.put(('done',report))
        except Exception as ex:
            msgs.put(('error',str(ex)))
    def start_run(dry_run):
        if not source_var.get().strip():
            messagebox.showwarning('Eksik bilgi', 'İşlenecek PDF, ZIP veya klasör seçin.')
            return
        if not dest_var.get().strip():
            messagebox.showwarning('Eksik bilgi', 'Sonuç klasörünü seçin.')
            return
        try:
            start = int(start_var.get().strip()) if start_var.get().strip() else None
        except ValueError:
            messagebox.showerror('Başlangıç numarası', 'Elle başlangıç için sadece 3 gibi pozitif tam sayı girin.')
            return
        args = (dry_run, source_var.get().strip(), ref_var.get().strip() or None, dest_var.get().strip(), start)
        b_preview.configure(state='disabled')
        b_run.configure(state='disabled')
        progress.start(12)
        show('--- Ön kontrol ---' if dry_run else '--- Referanslama başladı ---')
        threading.Thread(target=worker, args=args, daemon=True).start()
    b_preview = ttk.Button(pane, text='Sadece Önizle / Kontrol Et', command=lambda: start_run(True))
    b_preview.pack(side='left', padx=(0,10))
    b_run = ttk.Button(pane, text='PDF’leri Referansla ve Excel Oluştur', command=lambda: start_run(False))
    b_run.pack(side='left')
    def poll():
        try:
            while True:
                typ, m = msgs.get_nowait()
                if typ == 'status':
                    show(m)
                else:
                    progress.stop()
                    b_preview.configure(state='normal')
                    b_run.configure(state='normal')
                    show(m)
                    if typ == 'error': messagebox.showerror('İşlem durduruldu',m)
                    else: messagebox.showinfo('Önizleme' if 'ÖNİZLEME' in m else 'İşlem tamamlandı',m)
        except queue.Empty:
            pass
        root.after(150, poll)
    root.after(150, poll)
    root.mainloop()


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description="POL.MT referanslayıcı. Parametresiz çalıştırılırsa Windows arayüzü açılır.")
    ap.add_argument('--source', help='Kaynak ZIP, tek PDF veya PDF klasörü')
    ap.add_argument('--reference', help='Mevcut POL.MT kodlarının bulunduğu PDF')
    ap.add_argument('--out', help='Çıktı klasörü')
    ap.add_argument('--start', type=int, help='İsteğe bağlı ilk yeni referans sayısı')
    ap.add_argument('--dry-run', action='store_true', help='Sadece incele; dosya üretme')
    args = ap.parse_args()
    if not args.source:
        main_gui()
    else:
        if not args.out:
            ap.error('--out gerekli')
        records, note, counts = run(args.source, args.reference, args.out, args.start, args.dry_run, print)
        print(note)
        print('TOPLAM:', len(records), 'REFERANSLI:', sum(bool(x.get('Yeni Ref')) for x in records),
              'REFERANSSIZ:', counts['REFERANSSIZ'], 'DURUM:', dict(counts))
        print('İLK / SON:', next((x['Yeni Ref'] for x in records if x['Referans Durumu'] == 'YENİ REFERANS'), ''),
              next((x['Yeni Ref'] for x in reversed(records) if x['Referans Durumu'] == 'YENİ REFERANS'), ''))
