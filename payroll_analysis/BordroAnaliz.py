# -*- coding: utf-8 -*-
"""Yerel ve çevrimdışı bordro PDF analiz uygulaması.
Desteklenen ilk şablon: ÜCRET BORDROSU / 335.MDT formatı (metin içeren PDF).
"""
from __future__ import annotations
import argparse
import calendar
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
import sys
import traceback

import fitz  # PyMuPDF
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

MONTHS = {"ocak":1,"şubat":2,"subat":2,"mart":3,"nisan":4,"mayıs":5,"mayis":5,"haziran":6,"temmuz":7,"ağustos":8,"agustos":8,"eylül":9,"eylul":9,"ekim":10,"kasım":11,"kasim":11,"aralık":12,"aralik":12}
MONTH_NAMES = ["", "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]

# PDF yatay konumlarına göre gerçek sütun sınırları (A4 yatay, 842.25 pt).
# OCR veya rastgele whitespace ayırma yerine PDF metninin x koordinatları kullanılır.
EDGES = [24,40,117,157,185,204,225,245,263,297,333,372,408,442,474,511,546,579,615,649,680,716,748,783,826]
FIELDS = [
    "Sıra No", "Adı Soyadı", "T.C. Kimlik No", "Giriş Tarihi", "Çıkış Tarihi",
    "Çalışma Günü", "Tatil Günü", "SGK Günü", "Günlük Kazanç", "Asıl Ücret",
    "Ek Ücretler / Sosyal Yardım", "SGK Prim Matrahı", "SGK İşçi / SGDP Primi",
    "İşsizlik Sigortası", "Kümülatif G.V. Matrahı", "Gelir Vergisi Matrahı",
    "Brüt Gelir Vergisi", "Asgari Ücret G.V. İndirimi", "Gelir Vergisi Kesintisi",
    "Damga Vergisi", "Net Ücret", "Diğer Kesinti", "Ödenecek Ücret", "İmza Sıra"
]
MONEY_FIELDS = FIELDS[8:23]
COUNT_FIELDS = FIELDS[5:8]
CUMULATIVE_FIELD = "Kümülatif G.V. Matrahı"
PRIM_FIELDS = [
    "SGK İşçi", "SGDP İşçi", "İşsizlik İşçi", "İşçi Toplam",
    "SGK İşveren", "SGDP İşveren", "İşsizlik İşveren", "İşveren Toplam",
    "SGK Genel Toplam", "SGDP Genel Toplam", "İşsizlik Genel Toplam", "Genel Prim Toplamı"
]
MONTHLY_FIELDS = COUNT_FIELDS + MONEY_FIELDS + PRIM_FIELDS
TOTALABLE = set(MONTHLY_FIELDS) - {CUMULATIVE_FIELD, "Günlük Kazanç"}
NAVY = "17283F"; NAVY2="233E5C"; TEAL="0A7D81"; SKY="E8F5F5"; PALE="F2F6FB"; WHITE="FFFFFF"; INK="27364B"; GRAY="65758A"; AMBER="FFF1CE"; GREEN="E8F5EB"; RED="FDECEC"
TL_FMT = '#,##0.00 "₺";[Red](#,##0.00 "₺");-'
NUM_FMT = '#,##0.00;[Red](#,##0.00);-'
INTEGER_FMT = '#,##0;[Red](#,##0);-'


def numeric(value):
    if value is None or str(value).strip() == "": return 0.0
    txt = re.sub(r"[^0-9,.-]", "", str(value).strip())
    if not txt: return 0.0
    if "," in txt: txt = txt.replace(".", "").replace(",", ".")
    try: return float(Decimal(txt))
    except (InvalidOperation, ValueError): return 0.0


def classify_field(label, value):
    if label in ("Adı Soyadı", "T.C. Kimlik No", "Giriş Tarihi", "Çıkış Tarihi"):
        return str(value or "").strip()
    if label in ("Sıra No", "İmza Sıra") or label in COUNT_FIELDS:
        return int(numeric(value)) if str(value or "").strip() else 0
    return numeric(value)


def lines_by_y(page):
    """Yatay çizgideki kelimeleri satır olarak birleştirir; metin sırası karışabilir."""
    ordered = sorted(page.get_text("words"), key=lambda v: (v[1], v[0]))
    groups=[]
    for item in ordered:
        y=item[1]
        if not groups or abs(groups[-1][0]-y)>2.5:
            groups.append([y,[item]])
        else:
            groups[-1][1].append(item)
    return [(y,sorted(words,key=lambda w:w[0])) for y,words in groups]


def region_cells(words, width):
    buckets=[[] for _ in FIELDS]
    for x0,y0,x1,y1,txt,*rest in words:
        x= x0*842.25/width
        for i in range(len(FIELDS)):
            if EDGES[i]<=x<EDGES[i+1]:
                buckets[i].append((x,txt));break
    return [" ".join(t for _,t in sorted(group)) for group in buckets]


def parse_period(text):
    match = re.search(r"\b(20\d{2})\s+(Ocak|Şubat|Subat|Mart|Nisan|Mayıs|Mayis|Haziran|Temmuz|Ağustos|Agustos|Eylül|Eylul|Ekim|Kasım|Kasim|Aralık|Aralik)\b", text,re.I)
    if not match: return None,None
    return int(match.group(1)),MONTHS[match.group(2).casefold()]


def parse_company(text):
    m=re.search(r"(?im)^\s*Unvan\.*\s*:\s*(.*?)\s*(?:Sayfa\s*\d+)?\s*$",text)
    return re.sub(r"\s+"," ",m.group(1)).strip() if m else "Bilinmeyen İşveren"


@dataclass
class Parsed:
    path: Path
    company: str = ""
    year: int = 0
    month: int = 0
    pages: int = 0
    staff: list = field(default_factory=list)
    totals: dict = field(default_factory=dict)
    prim: dict = field(default_factory=dict)
    raw: list = field(default_factory=list)
    errors: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    checks: list = field(default_factory=list)
    included: bool = False

    @property
    def period(self): return f"{self.year}-{self.month:02d}" if self.year and self.month else "BELİRSİZ"

    @property
    def status(self):
        if self.errors: return "HATA"
        if self.warnings or any(not c[2] for c in self.checks): return "KONTROL GEREKLİ"
        return "OK"


def parse_pdf(path):
    p=Parsed(path=Path(path))
    try:
        doc=fitz.open(str(path));p.pages=len(doc)
    except Exception as e:
        p.errors.append("PDF açılamadı: "+str(e));return p
    period_candidates=set();company_candidates=set();totals_rows=[];prims=[]
    for page_idx,page in enumerate(doc,1):
        raw=page.get_text("text",sort=True)
        p.raw.append((page_idx,raw))
        if len(raw.strip())<70:
            p.errors.append(f"Sayfa {page_idx}: Seçilebilir metin bulunamadı. Taranmış PDF/OCR gerekebilir.");continue
        period=parse_period(raw)
        if all(period): period_candidates.add(period)
        company=parse_company(raw)
        if company!="Bilinmeyen İşveren": company_candidates.add(company)
        lines=lines_by_y(page)
        header_y=None
        total_y_positions=[]
        for y,ws in lines:
            text=" ".join(w[4] for w in ws)
            if "Sıra" in text and "Ödenecek" in text and "SGK" in text: header_y=y
            if "TOPLAMLAR" in text.upper() and y>95:
                vals=region_cells(ws,page.rect.width)
                totals_rows.append((page_idx,vals));total_y_positions.append(y)
        if header_y is None:
            p.warnings.append(f"Sayfa {page_idx}: Bordro sütun başlığı bulunamadı.")
            continue
        stop=min(total_y_positions) if total_y_positions else page.rect.height-25
        last_no=None
        for y,ws in lines:
            if y<=header_y+9 or y>=stop-2:continue
            cells=region_cells(ws,page.rect.width)
            if not re.fullmatch(r"\d{1,5}",cells[0].strip()):continue
            if not cells[1].strip():continue
            if not re.fullmatch(r"\d{11}",re.sub(r"\s+","",cells[2])):continue
            record={key:classify_field(key, cells[i]) for i,key in enumerate(FIELDS)}
            record["Kaynak PDF"]=p.path.name;record["Kaynak Sayfa"]=page_idx
            p.staff.append(record);last_no=record["Sıra No"]
        # İşçi / İşveren / Toplam prim tablosu
        for y,ws in lines:
            string=" ".join(w[4] for w in ws)
            typ=None
            if re.search(r"İşçi\s+Primi",string,re.I): typ="İşçi"
            elif re.search(r"İşveren\s+Primi",string,re.I):typ="İşveren"
            elif re.match(r"^Toplam\b",string,re.I):typ="Toplam"
            if typ and any(w[0]<340 and w[0]>110 and re.search(r"\d",w[4]) for w in ws):
                vals={"SGK":0.0,"SGDP":0.0,"İşsizlik":0.0,"Toplam":0.0}
                for w in ws:
                    x=w[0]*842.25/page.rect.width
                    if 110<=x<171: col="SGK"
                    elif 171<=x<231:col="SGDP"
                    elif 231<=x<288:col="İşsizlik"
                    elif 288<=x<350:col="Toplam"
                    else:continue
                    vals[col]=numeric(w[4])
                prims.append((page_idx,typ,vals))
    doc.close()
    if len(period_candidates)==1:p.year,p.month=next(iter(period_candidates))
    elif not period_candidates:p.errors.append("Yıl/ay tespit edilemedi; dosya özete alınmadı.")
    else:p.errors.append("PDF sayfalarında farklı dönemler var: "+str(period_candidates))
    p.company=sorted(company_candidates)[0] if company_candidates else "Bilinmeyen İşveren"
    if len(company_candidates)>1:p.warnings.append("Sayfalarda farklı işveren unvanları var.")
    if not p.staff:p.errors.append("Personel satırı okunamadı. PDF şablonu farklı veya taranmış olabilir.")
    if len(totals_rows)==1:
        _,cells=totals_rows[0]
        p.totals={name:classify_field(name,cells[i]) for i,name in enumerate(FIELDS) if name in MONTHLY_FIELDS}
    elif len(totals_rows)>1:
        # Doğrulanmadan sayfa alt toplamlarını genel toplam olarak toplamak hatalı olabilir.
        p.errors.append("Birden fazla TOPLAMLAR satırı var. Çok sayfalı PDF toplam yapısı doğrulanmalı.")
    else:p.errors.append("Bordro TOPLAMLAR satırı bulunamadı.")
    if prims:
        if len(prims)!=3:
            p.warnings.append("SGK işçi/işveren/genel prim tablosu eksik veya tekrarlı.")
        m={typ:vals for _,typ,vals in prims}
        for typ,prefix in [("İşçi","İşçi"),("İşveren","İşveren"),("Toplam","Genel")]:
            vals=m.get(typ)
            if vals:
                p.prim["SGK Genel Toplam" if typ=="Toplam" else f"SGK {prefix}"]=vals["SGK"]
                p.prim["SGDP Genel Toplam" if typ=="Toplam" else f"SGDP {prefix}"]=vals["SGDP"]
                p.prim["İşsizlik Genel Toplam" if typ=="Toplam" else f"İşsizlik {prefix}"]=vals["İşsizlik"]
                p.prim["Genel Prim Toplamı" if typ=="Toplam" else f"{typ} Toplam"]=vals["Toplam"]
        if len(m)==3:
            for c in ["SGK","SGDP","İşsizlik","Toplam"]:
                delta=m["İşçi"][c]+m["İşveren"][c]-m["Toplam"][c]
                p.checks.append(("SGK prim dökümü "+c,round(delta,2),abs(delta)<=0.03))
    else:p.warnings.append("Alt SGK/SGDP prim tablosu bulunamadı.")
    if p.totals:
        for name in COUNT_FIELDS + MONEY_FIELDS:
            if name in ["Günlük Kazanç",CUMULATIVE_FIELD]:continue
            actual=round(sum(r.get(name,0) for r in p.staff),2)
            expected=round(p.totals.get(name,0),2)
            diff=round(actual-expected,2)
            if expected or actual:
                p.checks.append(("Personel ≈ bordro toplamı: "+name,diff,abs(diff)<=max(0.06,0.011*len(p.staff))))
        # Bordro net - diğer kesinti = ödenecek ücret eşitliği
        diff=round(p.totals.get("Net Ücret",0)-p.totals.get("Diğer Kesinti",0)-p.totals.get("Ödenecek Ücret",0),2)
        p.checks.append(("Net - Diğer kesinti = Ödenecek",diff,abs(diff)<0.03))
    return p


def prepare(paths):
    parsed=[parse_pdf(Path(x)) for x in sorted(set(str(Path(x).resolve()) for x in paths))]
    groups=defaultdict(list)
    for p in parsed:
        if not p.errors:groups[(p.company.casefold(),p.year,p.month)].append(p)
    for k,items in groups.items():
        if len(items)>1:
            for p in items:p.errors.append("Aynı şirket/dönemde birden fazla PDF var. Mükerrer sayımı önlemek için özete ALINMADI; dosyaları kontrol edin.")
    for p in parsed:p.included = not p.errors
    return parsed


def money(value):return float(round(float(value or 0),2))


def add_table(ws,first,last,headers,table_name):
    if last<=first:return
    t=Table(displayName=table_name,ref=f"A{first}:{get_column_letter(headers)}{last}")
    t.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True,showColumnStripes=False)
    ws.add_table(t)


def header(ws, labels, row=4):
    for col,txt in enumerate(labels,1):
        cell=ws.cell(row,col,txt);cell.fill=PatternFill('solid',fgColor=NAVY2)
        cell.font=Font(name="Aptos",bold=True,color=WHITE,size=10)
        cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    ws.row_dimensions[row].height=34
    ws.freeze_panes=f"D{row+1}"
    ws.sheet_view.showGridLines=False
    ws.sheet_properties.pageSetUpPr.fitToPage=True


def title(ws,text,subtitle,ncols):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=ncols)
    a=ws.cell(1,1,text);a.font=Font(name="Aptos Display",size=18,bold=True,color=WHITE)
    a.fill=PatternFill('solid',fgColor=NAVY)
    a.alignment=Alignment(vertical='center',indent=1);ws.row_dimensions[1].height=43
    ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=ncols)
    a=ws.cell(2,1,subtitle);a.font=Font(name="Aptos",size=10,italic=True,color=GRAY)
    a.alignment=Alignment(vertical='center',indent=1);ws.row_dimensions[2].height=24
    ws.sheet_view.showGridLines=False


def format_table(ws,number_cols=(),count_cols=(),date_cols=(),text_cols=()):
    for column in range(1,ws.max_column+1):
        ws.column_dimensions[get_column_letter(column)].width=17
    for c in text_cols:ws.column_dimensions[get_column_letter(c)].width=30
    for c in date_cols:ws.column_dimensions[get_column_letter(c)].width=15
    for r in range(5,ws.max_row+1):
        for c in range(1,ws.max_column+1):
            cell=ws.cell(r,c)
            cell.font=Font(name="Aptos",size=10,color=INK)
            cell.alignment=Alignment(vertical='center')
            if c in number_cols: cell.number_format=TL_FMT
            if c in count_cols: cell.number_format=INTEGER_FMT
        ws.row_dimensions[r].height=20
    ws.sheet_view.zoomScale=80
    ws.print_options.horizontalCentered=True
    ws.page_setup.orientation="landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage=True


def write_workbook(data,output):
    valid=sorted([p for p in data if p.included],key=lambda p:(p.company,p.year,p.month,p.path.name))
    wb=Workbook();panel=wb.active;panel.title="Gösterge Paneli"
    summary=wb.create_sheet("Aylık Özet"); staff=wb.create_sheet("Personel Detay")
    sgk=wb.create_sheet("SGK Primleri"); query=wb.create_sheet("Sorgu")
    check=wb.create_sheet("Kontrol"); source=wb.create_sheet("Kaynak Bilgileri"); raw=wb.create_sheet("PDF Tam Metin")
    generated=datetime.now().strftime('%d.%m.%Y %H:%M')
    info=f"Yerel PDF analizi • {generated} • Kabul edilen {len(valid)} / {len(data)} dosya • Dosyalar internet üzerinden gönderilmez"
    # Aylık özet
    monthly_cols=["Yıl","Ay No","Ay","Şirket","Kaynak PDF","Personel Sayısı"]+MONTHLY_FIELDS
    title(summary,"AYLIK BORDRO ÖZETİ",info,len(monthly_cols))
    header(summary,monthly_cols)
    for p in valid:
        values=[p.year,p.month,MONTH_NAMES[p.month],p.company,p.path.name,len(p.staff)]
        values.extend((None if f==CUMULATIVE_FIELD and not p.totals.get(f) else money((p.prim if f in PRIM_FIELDS else p.totals).get(f,0))) for f in MONTHLY_FIELDS)
        summary.append(values)
    format_table(summary,number_cols=[i for i,f in enumerate(monthly_cols,1) if f in MONTHLY_FIELDS and f not in COUNT_FIELDS],count_cols=[1,2,6]+[i for i,f in enumerate(monthly_cols,1) if f in COUNT_FIELDS],text_cols=[4,5]);
    summary.column_dimensions["C"].width=13
    add_table(summary,4,summary.max_row,len(monthly_cols),"AylikBordroTablosu")
    # Personel detay
    staff_cols=["Yıl","Ay No","Ay","Şirket","Kaynak PDF","PDF Sayfa"]+FIELDS
    title(staff,"PERSONEL BAZLI BORDRO",info,len(staff_cols));header(staff,staff_cols)
    for p in valid:
        for record in p.staff:
            staff.append([p.year,p.month,MONTH_NAMES[p.month],p.company,p.path.name,record["Kaynak Sayfa"]]+[record.get(f) for f in FIELDS])
    format_table(staff,number_cols=[i+7 for i,f in enumerate(FIELDS) if f in MONEY_FIELDS],count_cols=[1,2,6]+[i+7 for i,f in enumerate(FIELDS) if f in COUNT_FIELDS],text_cols=[4,5,8]);
    staff.column_dimensions['O'].width=16
    for r in range(5,staff.max_row+1):staff.cell(r,15).number_format='#,##0.0000'
    staff.column_dimensions['I'].width=20;staff.column_dimensions['J'].width=17
    for r in range(5,staff.max_row+1):staff.cell(r,9).number_format='@'
    add_table(staff,4,staff.max_row,len(staff_cols),"PersonelBordroTablosu")
    # SGK işçi / işveren ayrı tutarları
    prim_cols=["Yıl","Ay No","Ay","Şirket","Kaynak PDF"]+PRIM_FIELDS
    title(sgk,"SGK & SGDP PRİM DÖKÜMÜ",info,len(prim_cols));header(sgk,prim_cols)
    for p in valid:
        sgk.append([p.year,p.month,MONTH_NAMES[p.month],p.company,p.path.name]+[money(p.prim.get(f,0)) for f in PRIM_FIELDS])
    format_table(sgk,number_cols=range(6,len(prim_cols)+1),count_cols=[1,2],text_cols=[4,5])
    add_table(sgk,4,sgk.max_row,len(prim_cols),"SGKPrimTablosu")
    # Kontrol (hatalı dosyalar da görünür)
    check_cols=["Kaynak PDF","Şirket","Yıl","Ay","Sayfa","Personel","Dahil Mi?","Durum","Kontrol Adı","Fark (TL)","Başarılı?","Açıklama"]
    title(check,"DENETİM & MUTABAKAT KONTROLLERİ",info,len(check_cols));header(check,check_cols)
    for p in data:
        items=p.checks or [("Yapı kontrolü",0,not p.errors)]
        for j,(label,diff,ok) in enumerate(items):
            description=" | ".join(p.errors+p.warnings) if j==0 else ""
            check.append([p.path.name,p.company,p.year or '',MONTH_NAMES[p.month] if p.month else '',p.pages,len(p.staff),"EVET" if p.included else "HAYIR",p.status,label,diff,"EVET" if ok else "HAYIR",description])
    format_table(check,number_cols=[10],count_cols=[3,5,6],text_cols=[1,2,9,12]);check.column_dimensions['L'].width=86
    check.column_dimensions['I'].width=49
    add_table(check,4,check.max_row,len(check_cols),"BordroKontrolTablosu")
    for r in range(5,check.max_row+1):
        if check.cell(r,8).value!="OK":check.cell(r,8).fill=PatternFill('solid',fgColor=AMBER if check.cell(r,8).value=="KONTROL GEREKLİ" else RED)
        if check.cell(r,11).value=="HAYIR":check.cell(r,11).fill=PatternFill('solid',fgColor=RED)
    # Kaynak / raw
    src_cols=["Kaynak PDF","Tam Dosya Yolu","Şirket","Yıl","Ay","Sayfa Sayısı","Personel","Özete Dahil","İşlem Sonucu"]
    title(source,"KAYNAK DOSYA İZİ",info,len(src_cols));header(source,src_cols)
    for p in data:
        source.append([p.path.name,str(p.path),p.company,p.year,MONTH_NAMES[p.month] if p.month else '',p.pages,len(p.staff),"EVET" if p.included else "HAYIR",p.status])
    format_table(source,count_cols=[4,6,7],text_cols=[1,2,3]);source.column_dimensions['B'].width=100
    add_table(source,4,source.max_row,len(src_cols),"KaynakDosyalarTablosu")
    title(raw,"PDF TAM METİN ARŞİVİ","Tüm PDF sayfalarının metin katmanı; gerektiğinde kaynakla karşılaştırılabilir.",4)
    header(raw,["PDF","Sayfa","Satır No","PDF'den Okunan Satır"])
    for p in data:
        for page_no,txt in p.raw:
            for li,line in enumerate(txt.splitlines(),1):
                raw.append([p.path.name,page_no,li,line])
    format_table(raw,count_cols=[2,3],text_cols=[1,4]);raw.column_dimensions['D'].width=120
    add_table(raw,4,raw.max_row,4,"PdfMetinTablosu")
    # Excel üzerinde canlı sorgu - kullanıcı yıl, metrik, ay aralığı seçer
    title(query,"ESNEK BORDRO SORGUSU","B4–B7 alanlarını değiştir: Excel toplamları otomatik hesaplar.",8)
    lab=[(4,"Yıl"),(5,"İstenen kalem"),(6,"Başlangıç ayı (1–12)"),(7,"Bitiş ayı (1–12)")]
    for r,label in lab:
        query.cell(r,1,label).font=Font(bold=True,color=NAVY,size=11)
        query.cell(r,2).fill=PatternFill('solid',fgColor=SKY)
        query.cell(r,2).border=Border(bottom=Side(style='thin',color=TEAL))
    years=sorted({p.year for p in valid})
    query['B4']=years[-1] if years else 2025
    query['B5']="SGK Prim Matrahı"
    query['B6']=1;query['B7']=12
    year_validation=DataValidation(type="list",formula1='"'+','.join(str(y) for y in years or [2025])+'"');query.add_data_validation(year_validation);year_validation.add(query['B4'])
    # Metriğin listesi, gizlenmeyen referans sütununda kayıtlıdır
    for ix,name in enumerate(TOTALABLE and [f for f in MONTHLY_FIELDS if f in TOTALABLE],4):
        query.cell(ix,10,name)
    stop=3+len([f for f in MONTHLY_FIELDS if f in TOTALABLE])
    dv=DataValidation(type="list",formula1=f"$J$4:$J${stop}");query.add_data_validation(dv);dv.add(query['B5'])
    monval=DataValidation(type='whole',operator='between',formula1='1',formula2='12');query.add_data_validation(monval);monval.add(query['B6']);monval.add(query['B7'])
    query.column_dimensions['J'].hidden=True
    query['A10']='SEÇİLİ DÖNEM TOPLAMI';query['A10'].font=Font(bold=True,color=WHITE,size=12)
    query['A10'].fill=PatternFill('solid',fgColor=NAVY)
    query['B10']='=IF(B6>B7,"Ay aralığını kontrol edin",SUM(B14:B25))'
    query['B10'].number_format=TL_FMT;query['B10'].font=Font(bold=True,color=TEAL,size=17)
    query['A12']='Ay';query['B12']='Seçili kalem toplamı';query['A12'].font=Font(bold=True,color=WHITE);query['B12'].font=Font(bold=True,color=WHITE)
    query['A12'].fill=PatternFill('solid',fgColor=NAVY2);query['B12'].fill=PatternFill('solid',fgColor=NAVY2)
    maxrow= max(summary.max_row,5)
    endcol=get_column_letter(len(monthly_cols))
    for n in range(1,13):
        rr=13+n
        query.cell(rr,1,n).number_format='"'+MONTH_NAMES[n]+'"'
        # SUMPRODUCT sayısal yıl/ay karşılaştırır; INDEX/MATCH istenen kolonun sayısal değerini dinamik seçer
        f=(f'=IF(OR($B$6>A{rr},$B$7<A{rr}),0,'
           f'SUMPRODUCT((\'Aylık Özet\'!$A$5:$A${maxrow}=$B$4)*'
           f'(\'Aylık Özet\'!$B$5:$B${maxrow}=A{rr})*'
           f'INDEX(\'Aylık Özet\'!$A$5:${endcol}${maxrow},0,'
           f'MATCH($B$5,\'Aylık Özet\'!$A$4:${endcol}$4,0))))')
        query.cell(rr,2,f).number_format=TL_FMT
        query.cell(rr,2).fill=PatternFill('solid',fgColor=PALE if n%2==0 else WHITE)
    query['A27']='NOT';query['B27']='Kümülatif G.V. matrahı yıllar/aylar arasında toplamaya uygun olmadığından sorgu listesinden çıkarıldı.'
    query.merge_cells('B27:H27');query['B27'].alignment=Alignment(wrap_text=True)
    query['B27'].font=Font(italic=True,color=GRAY,size=10)
    query.row_dimensions[27].height=34
    query.column_dimensions['A'].width=32;query.column_dimensions['B'].width=29
    for c in 'CDEFGH':query.column_dimensions[c].width=12
    query.freeze_panes="A13";query.sheet_view.showGridLines=False
    # KPI paneli
    title(panel,"BORDRO YÖNETİM PANELİ",info,13)
    total_mat=sum(p.totals.get("SGK Prim Matrahı",0) for p in valid)
    total_due=sum(p.totals.get("Ödenecek Ücret",0) for p in valid)
    total_net=sum(p.totals.get("Net Ücret",0) for p in valid)
    total_prims=sum(p.prim.get("Genel Prim Toplamı",0) for p in valid)
    stats=[("SGK PRİM MATRAHI",total_mat,2,4),("ÖDENECEK ÜCRET",total_due,5,7),("NET ÜCRET",total_net,8,10),("GENEL PRİM TOPLAMI",total_prims,11,13)]
    for name,value,left,right in stats:
        panel.merge_cells(start_row=4,start_column=left,end_row=4,end_column=right)
        panel.merge_cells(start_row=5,start_column=left,end_row=6,end_column=right)
        top=panel.cell(4,left,name);top.font=Font(bold=True,color=WHITE,size=10);top.fill=PatternFill('solid',fgColor=NAVY2)
        top.alignment=Alignment(horizontal='center',vertical='center')
        num=panel.cell(5,left,money(value));num.number_format=TL_FMT;num.font=Font(bold=True,color=TEAL,size=18)
        num.fill=PatternFill('solid',fgColor=SKY);num.alignment=Alignment(horizontal='center',vertical='center')
    panel.row_dimensions[4].height=27;panel.row_dimensions[5].height=32;panel.row_dimensions[6].height=18
    panel['B8']="Dosya sayısı";panel['C8']=len(data)
    panel['E8']="Özete alınan";panel['F8']=len(valid)
    panel['H8']="Personel satırı";panel['I8']=sum(len(p.staff) for p in valid)
    panel['K8']="Kontrol gerektiren";panel['L8']=sum(p.status!="OK" for p in data)
    for c in ['B8','E8','H8','K8']:panel[c].font=Font(color=GRAY,bold=True)
    for c in ['C8','F8','I8','L8']:panel[c].font=Font(color=NAVY,bold=True,size=12)
    panel['B10']="AYLIK KARŞILAŞTIRMA";panel['B10'].font=Font(color=NAVY,bold=True,size=13)
    panel['B11']='Ay / yıl';panel['C11']='SGK Prim Matrahı';panel['D11']='Ödenecek Ücret';panel['E11']='Net Ücret';panel['F11']='Genel Prim'
    for c in range(2,7):panel.cell(11,c).fill=PatternFill('solid',fgColor=NAVY2);panel.cell(11,c).font=Font(color=WHITE,bold=True)
    for idx,p in enumerate(valid,12):
        panel.cell(idx,2,f"{MONTH_NAMES[p.month]} {p.year}")
        for c,v in [(3,p.totals.get('SGK Prim Matrahı',0)),(4,p.totals.get('Ödenecek Ücret',0)),(5,p.totals.get('Net Ücret',0)),(6,p.prim.get('Genel Prim Toplamı',0))]:
            panel.cell(idx,c,money(v)).number_format=TL_FMT
    if valid:
        chart=BarChart();chart.title="Aylık SGK Matrahı / Ödenecek Ücret";chart.y_axis.title="TL";chart.x_axis.title="Ay"
        chart.height=10;chart.width=24;chart.style=10
        chart.add_data(Reference(panel,min_col=3,max_col=4,min_row=11,max_row=11+len(valid)),titles_from_data=True)
        chart.set_categories(Reference(panel,min_col=2,min_row=12,max_row=11+len(valid)))
        panel.add_chart(chart,"H11")
    for col in range(1,18):panel.column_dimensions[get_column_letter(col)].width=15
    panel.column_dimensions['B'].width=19;panel.column_dimensions['C'].width=20;panel.column_dimensions['D'].width=21
    panel.freeze_panes="B11";panel.sheet_view.showGridLines=False
    wb.active=0
    wb.properties.title="Bordro analiz ve 12 aylık konsolidasyon"
    wb.properties.subject="Yerel bordro PDF veri çıkarımı ve mutabakat"
    wb.properties.creator="Bordro Analiz - Offline"
    Path(output).parent.mkdir(parents=True,exist_ok=True)
    wb.save(str(output))
    return Path(output)


def query_value(items,metric,year=None,start=1,end=12):
    return round(sum((p.prim if metric in PRIM_FIELDS else p.totals).get(metric,0)
        for p in items if p.included and (year is None or p.year==year) and start<=p.month<=end),2)


def cli():
    parser=argparse.ArgumentParser(description="İnternete bağlanmadan bordro PDF'lerini Excel'e aktarır")
    parser.add_argument('--pdf',nargs='+',help='Bir veya daha fazla PDF')
    parser.add_argument('--folder',help='Klasördeki tüm PDF dosyalarını tara (alt klasörler dahil)')
    parser.add_argument('--output',help='Çıktı dosyası (xlsx)')
    args=parser.parse_args()
    if args.pdf or args.folder:
        paths=[Path(x) for x in args.pdf or []]
        if args.folder:paths+=list(Path(args.folder).rglob('*.pdf'))
        if not paths:print('PDF bulunamadı.');return 2
        data=prepare(paths)
        for p in data:print(f"{p.path.name} | {p.period} | {len(p.staff)} personel | {p.status} | {'; '.join(p.errors+p.warnings)}")
        out=write_workbook(data,args.output or 'Bordro_Analiz_Raporu.xlsx')
        print('Rapor:',out.resolve());return 0
    run_gui();return 0


def run_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    class Application(tk.Tk):
        def __init__(self):
            super().__init__()
            self.title('Bordro Analiz • Yerel PDF → Excel')
            self.geometry('900x680');self.minsize(740,550)
            self.configure(bg='#F1F6F9')
            self.paths=[];self.data=[]
            style=ttk.Style(self)
            try:style.theme_use('clam')
            except tk.TclError:pass
            style.configure('TButton',font=('Segoe UI',10),padding=8)
            style.configure('TLabel',background='#F1F6F9',font=('Segoe UI',10))
            style.configure('Title.TLabel',background='#F1F6F9',foreground='#17283F',font=('Segoe UI',19,'bold'))
            style.configure('TNotebook.Tab',font=('Segoe UI',10,'bold'),padding=(15,10))
            frame=ttk.Frame(self,padding=20);frame.pack(fill='both',expand=True)
            ttk.Label(frame,text='Bordro PDF Analiz Merkezi',style='Title.TLabel').pack(anchor='w')
            ttk.Label(frame,text='Tüm işlemler bilgisayarınızda yapılır • İnternet / API / dosya yükleme yok').pack(anchor='w',pady=(0,12))
            notebook=ttk.Notebook(frame);notebook.pack(fill='both',expand=True)
            a=ttk.Frame(notebook,padding=12);b=ttk.Frame(notebook,padding=12)
            notebook.add(a,text='1 • PDF Yükle & Excel Oluştur');notebook.add(b,text='2 • Hızlı Sorgula')
            top=ttk.Frame(a);top.pack(fill='x')
            ttk.Button(top,text='PDF Seç (+)',command=self.choose_files).pack(side='left',padx=(0,7))
            ttk.Button(top,text='Klasör Ekle (+)',command=self.choose_folder).pack(side='left',padx=(0,7))
            ttk.Button(top,text='Listeyi Temizle',command=self.clear).pack(side='left')
            self.files=tk.Listbox(a,height=10,font=('Segoe UI',10),selectmode='extended')
            self.files.pack(fill='both',expand=True,pady=12)
            ttk.Button(a,text='Seçilen Dosyaları Listeden Kaldır',command=self.remove_selected).pack(anchor='w')
            outrow=ttk.Frame(a);outrow.pack(fill='x',pady=(15,8))
            ttk.Label(outrow,text='Çıktı Excel').pack(side='left',padx=(0,10))
            self.output=tk.StringVar(value=str(Path.home()/'Desktop'/'Bordro_Analiz_Raporu.xlsx'))
            ttk.Entry(outrow,textvariable=self.output).pack(side='left',fill='x',expand=True)
            ttk.Button(outrow,text='Seç',command=self.choose_output).pack(side='left',padx=5)
            ttk.Button(a,text='ANALİZ ET & PROFESYONEL EXCEL OLUŞTUR',command=self.build).pack(fill='x',pady=8)
            self.log=tk.Text(a,height=9,font=('Consolas',9),bg='#FFFFFF',state='disabled')
            self.log.pack(fill='both',expand=True,pady=(5,0))
            ttk.Label(b,text='Önce ilk sekmeden PDF’leri analiz et. Bu bölüm seçilen verilerden anlık toplam verir.').pack(anchor='w',pady=(0,16))
            form=ttk.Frame(b);form.pack(anchor='w',fill='x')
            ttk.Label(form,text='Kalem',width=22).grid(row=0,column=0,sticky='w',pady=7)
            self.metric=tk.StringVar(value='SGK Prim Matrahı')
            self.metric_box=ttk.Combobox(form,textvariable=self.metric,values=[f for f in MONTHLY_FIELDS if f in TOTALABLE],state='readonly',width=32)
            self.metric_box.grid(row=0,column=1,pady=7,sticky='w')
            ttk.Label(form,text='Yıl',width=22).grid(row=1,column=0,sticky='w',pady=7)
            self.year=tk.StringVar(value='Tümü');self.year_box=ttk.Combobox(form,textvariable=self.year,values=['Tümü'],state='readonly',width=32)
            self.year_box.grid(row=1,column=1,pady=7,sticky='w')
            ttk.Label(form,text='Başlangıç ayı',width=22).grid(row=2,column=0,sticky='w',pady=7)
            self.start=tk.IntVar(value=1);ttk.Combobox(form,textvariable=self.start,values=list(range(1,13)),state='readonly',width=32).grid(row=2,column=1,pady=7,sticky='w')
            ttk.Label(form,text='Bitiş ayı',width=22).grid(row=3,column=0,sticky='w',pady=7)
            self.end=tk.IntVar(value=12);ttk.Combobox(form,textvariable=self.end,values=list(range(1,13)),state='readonly',width=32).grid(row=3,column=1,pady=7,sticky='w')
            ttk.Button(b,text='TOPLAMI HESAPLA',command=self.calculate).pack(anchor='w',pady=(20,12))
            self.result=tk.StringVar(value='Henüz PDF analizi yapılmadı.')
            ttk.Label(b,textvariable=self.result,style='Title.TLabel',wraplength=650).pack(anchor='w',pady=8)
            ttk.Label(b,text='Not: Kümülatif vergi matrahı yanlış yıllık toplam oluşturmamak için toplama seçeneklerinde yok.').pack(anchor='w',pady=12)
        def choose_files(self):
            files=filedialog.askopenfilenames(title='Bordro PDF dosyalarını seç',filetypes=[('PDF','*.pdf')]);self.add(files)
        def choose_folder(self):
            folder=filedialog.askdirectory(title='Bordro PDF klasörü');self.add(Path(folder).rglob('*.pdf') if folder else [])
        def choose_output(self):
            out=filedialog.asksaveasfilename(defaultextension='.xlsx',filetypes=[('Excel','*.xlsx')],initialfile='Bordro_Analiz_Raporu.xlsx')
            if out:self.output.set(out)
        def add(self,values):
            count=0
            for f in values:
                s=str(Path(f).resolve())
                if s not in self.paths:
                    self.paths.append(s);self.files.insert('end',s);count+=1
            self.say(f'{count} PDF eklendi. Toplam: {len(self.paths)}')
        def clear(self):self.paths=[];self.data=[];self.files.delete(0,'end');self.say('Liste temizlendi.')
        def remove_selected(self):
            for idx in reversed(self.files.curselection()):
                self.paths.pop(idx);self.files.delete(idx)
        def say(self,message):
            self.log.config(state='normal');self.log.insert('end',message+'\n');self.log.see('end');self.log.config(state='disabled');self.update_idletasks()
        def build(self):
            if not self.paths:messagebox.showwarning('PDF gerekli','Önce PDF veya klasör ekleyin.');return
            try:
                self.say('PDF içeriği işleniyor...')
                self.data=prepare(self.paths)
                for p in self.data:
                    self.say(f'{p.path.name} • {p.period} • {len(p.staff)} kayıt • {p.status}')
                    for issue in p.errors+p.warnings:self.say('  ! '+issue)
                out=write_workbook(self.data,self.output.get())
                years=sorted({p.year for p in self.data if p.included})
                self.year_box['values']=['Tümü']+[str(y) for y in years]
                self.year.set(str(years[-1]) if years else 'Tümü')
                self.say('RAPOR HAZIR: '+str(out))
                valid=sum(p.included for p in self.data)
                messagebox.showinfo('Excel oluşturuldu',f'Rapor: {out}\nÖzete alınan: {valid}/{len(self.data)} PDF.\nSorunlu dosyalar Kontrol sayfasındadır.')
            except Exception as e:
                self.say('HATA: '+str(e));self.say(traceback.format_exc())
                messagebox.showerror('İşlem hatası',str(e))
        def calculate(self):
            if not self.data:messagebox.showinfo('Bilgi','Önce PDF analizini çalıştırın.');return
            if self.start.get()>self.end.get():messagebox.showwarning('Ay seçimi','Başlangıç ayı bitiş ayından büyük.');return
            year=int(self.year.get()) if self.year.get()!='Tümü' else None
            v=query_value(self.data,self.metric.get(),year,self.start.get(),self.end.get())
            formatted=f'{v:,.2f}'.replace(',','X').replace('.',',').replace('X','.')
            suffix='gün' if self.metric.get() in COUNT_FIELDS else 'TL'
            self.result.set(f'{self.metric.get()}: {formatted} {suffix}')
    Application().mainloop()


if __name__=='__main__':sys.exit(cli())
