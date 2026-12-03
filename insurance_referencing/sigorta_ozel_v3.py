#!/usr/bin/env python3
"""Poliçe klasöründen Excel çıktısı, OCR KULLANMAZ.
Kullanım: python sigorta_ozel_v3.py PDFLER -o Sigorta_Sonuc.xlsx
Gereksinimler: pymupdf, mini_excel
"""
import argparse, re, unicodedata
from pathlib import Path
from datetime import datetime
import fitz
from mini_excel import Workbook, SpreadsheetFile
from sigorta_toplu_v2 import data, key, amount, DATE, NUM

def gettype(s, old):
 k=key(s)
 if 'DASK' in k[:1200] or 'DEPREM SIGORTASI' in k[:1500]:return 'ZORUNLU DEPREM SİGORTASI'
 if 'SAGLIK' in k[:1500]:return 'SAĞLIK SİGORTASI'
 if 'KASKO' in k[:1500]:return 'GENİŞLETİLMİŞ KASKO POLİÇESİ' if 'GENISLETILMIS' in k[:1500] else 'KASKO POLİÇESİ'
 if 'TRAFIK' in k[:1400] or 'ZORUNLU MALI SORUMLULUK' in k[:1400]:return 'TRAFİK SİGORTASI'
 if 'ISYERI' in k[:1400] or 'IS YERI' in k[:1400]:return 'İŞYERİ SİGORTASI'
 if 'MESLEKI' in k[:1600] and 'SORUMLULUK' in k[:1600]:return 'MESLEKİ SORUMLULUK SİGORTASI'
 if 'YESIL KART' in k[:1400]:return 'YEŞİL KART SİGORTASI'
 return old if old not in ('TÜR KONTROLÜ','DİĞER SİGORTA') else None

def parse(path):
 r=data(path)
 r['Dosya']=re.sub(r'^\d{3}__','',path.name)
 if r['Kontrol']=='PDF OKUNAMADI':
  r.update({'Belge':'BELİRLENEMEDİ','Kontrol':'PDF OKUNAMADI'});return r
 try:
  with fitz.open(path) as d:
   pages=[d[i].get_text(sort=True) for i in range(min(4,len(d)))]
 except Exception:return r
 first=pages[0] if pages else '';full='\n'.join(pages);fk=key(first); lines=first.splitlines();alllines=full.splitlines();name=key(path.stem)
 if len(full.strip())<80:
  r.update({'Tür':None,'Belge':'BELİRLENEMEDİ','Kontrol':'METİN YOK - OCR KULLANILMADI','Not':'PDF görüntü tabanlı veya metin katmanı yok. OCR kullanılmadı; elle kontrol edin.'});return r
 r['Tür']=gettype(first,r['Tür'])
 # AXA'nın bazı PDF'lerinde başlıktaki Unicode eşleme tablosu bozuk:
 # AXA GENİŞLETİLMİŞ MAKSİMUM KASKO kısmı seçilebilir METİN olarak
 # "$;$ *(1ùú/(7ù/0ùú 0$.6ù080 .$6.2" biçiminde çıkar.
 # Bu, OCR değil doğrudan PDF metin katmanının düzenine özel kuraldır.
 if '$;$' in first[:600] and '*(1ùú/(7ù/0ùú' in first[:1600] and '.$6.2' in first[:1600]:
  r['Tür']='GENİŞLETİLMİŞ KASKO POLİÇESİ'
  for li in lines[:70]:
   if 'Poliçe No:' in li and 'Acente No:' in li:
    match=re.search(r'Poliçe\s*No\s*:\s*:?\s*(\d{7,15})',li,re.I)
    if match:r['Poliçe No']=match.group(1)
   if li.strip().startswith('%DûODQJÖo'):
    match=re.search(DATE,li)
    if match:r['Başlangıç']=match.group(1).replace('/','.').replace('-','.')
   if li.strip().startswith('%LWLû'):
    match=re.search(DATE,li)
    if match:r['Bitiş']=match.group(1).replace('/','.').replace('-','.')
   if 'Plaka No' in li:
    match=re.search(r'Plaka\s+No\s+([0-9]{2}[A-Z]{1,3}[0-9]{2,5})',li)
    if match:r['Plaka']=match.group(1)
 # Only HEADER or document filename can establish endorsement/cancellation.
 header=fk[:650]
 is_cancel=bool(re.search(r'IPTAL(?:NAME|I| EDILEN| EKBELGESI| POLICESI| ZEYLI)|SIGORTA IPTAL|FESIH|\bIPTAL\b',header)) or bool(re.search(r'IPTAL|FESIH',name))
 is_end=bool(re.search(r'ZEYILNAME|ZEYILNAMESI|\bZEYIL\b|EKBELGESI|EK BELGESI|POLICE EKI|POLICESI EKI|\bIADE\b',header)) or bool(re.search(r'ZEYIL|EKBELGE|POLICE.EKI',name))
 # Standard forms show "Poliçe / Yenileme / Zeyil / Ürün No" -> NOT an endorsement!
 if 'POLICE / YENILEME / ZEYIL / URUN NO' in header and not re.search(r'ZEYILNAME|EKBELGESI|POLICE EKI',header):is_end=bool(re.search(r'ZEYIL|EKBELGE|POLICE.EKI',name))
 r['Belge']='İPTAL' if is_cancel else 'ZEYİL' if is_end else 'ANA POLİÇE'
 if r['Tür'] and r['Belge'] in ('ZEYİL','İPTAL'):r['Tür']+=f" ({r['Belge']})"
 # Printed group health number includes a soft-hyphen and suffix.
 for line in alllines[:90]:
  if r['Poliçe No']:break
  k=key(line)
  if 'POLICE NO' in k:
   m=re.search(r'Poliçe\s*No\s*:?\s*(\d{4,15})(?:[\u00ad-](\d{1,3}))?',line,re.I)
   if m:
    r['Poliçe No']=m.group(1)+(('-'+m.group(2)) if m.group(2) else '');break
  if re.search('POLICE NO',k) and 'EK NO' in k and 'BASLAMA' in k:
   # Matrix-style column headers, next row contains values
   idx=alllines.index(line)
   for candidate in alllines[idx+1:idx+6]:
    tokens=re.findall(r'\d{7,15}',candidate)
    if tokens:
     r['Poliçe No']=tokens[2] if len(tokens)>=3 else tokens[0];break
 # Doga traffic form: policy number is a matrix line, not 'Poliçe No'.
 if not r['Poliçe No']:
  for line in alllines[:75]:
   if 'POLICE / YENILEME / ZEYIL / URUN NO' in key(line):
    m=re.search(r':\s*(\d{7,15})',line)
    if m:r['Poliçe No']=m.group(1);break
 # AXA / Sompo and compact field lines: sort date by explicit label, not installment.
 for line in alllines[:110]:
  k=key(line)
  # Both start/end on same line
  if re.search(r'BASLA',k) and re.search(r'BITIS',k):
   dates=re.findall(DATE,line)
   if len(dates)>=2:r['Başlangıç']=dates[0].replace('/','.').replace('-','.');r['Bitiş']=dates[1].replace('/','.').replace('-','.');break
 # If starts and ends in matrix on next line
 for ix,line in enumerate(alllines[:95]):
  k=key(line)
  if 'BASLAMA TARIHI' in k and 'BITIS TARIHI' in k and not re.findall(DATE,line):
   nxt=' '.join(alllines[ix+1:ix+5]);d=re.findall(DATE,nxt)
   if len(d)>=2:r['Başlangıç']=d[0].replace('/','.').replace('-','.');r['Bitiş']=d[1].replace('/','.').replace('-','.');break
 # Explicit group policy fields often on same row as policy no, use labeled dates within row.
 for line in alllines[:100]:
  norm=key(line)
  if 'POLICE BASLANGIC TARIHI' in norm:
   m=re.search(DATE,line[norm.find('POLICE BASLANGIC TARIHI'):]);
   if m:r['Başlangıç']=m.group(1).replace('/','.').replace('-','.')
  if 'POLICE BITIS TARIHI' in norm:
   m=re.search(DATE,line[norm.find('POLICE BITIS TARIHI'):]);
   if m:r['Bitiş']=m.group(1).replace('/','.').replace('-','.')
 # For true endorsement use amendment's own financial effect; if absent DON'T reuse original policy amount.
 if r['Belge'] in ('ZEYİL','İPTAL'):
  selected=None
  candidates=['ZEYIL TOPLAM KATKI PRIM TUTARI','ZEYIL ODENECEK PRIM','ZEYIL PRIMI','IADE EDILECEK PRIM','IADE PRIMI','IPTAL EDILEN PRIM TUTARI','TOPLAM ODENECEK PRIM','ODENECEK PRIM','ODENECEK TUTAR','BRUT PRIM']
  for lab in candidates:
   for line in alllines:
    k=key(line);m=re.search(r'\b'+lab+r'\b',k)
    if m:
     nm=re.search(NUM,line[m.end():]);
     if nm:
      v=amount(nm.group(0))
      if v is not None:selected=(v,lab,line[:180]);break
   if selected:break
  if selected:r['Prim'],r['Prim Etiketi'],r['Kanıt']=selected
  else:r['Prim']=None;r['Prim Etiketi']=None;r['Kanıt']=None
 # If is an original health policy prefer policy total, never an endorsement premium.
 if r['Belge']=='ANA POLİÇE' and r['Tür']=='SAĞLIK SİGORTASI':
  for line in alllines:
   k=key(line);m=re.search(r'POLICE TOPLAM KATKI PRIM TUTARI',k)
   if m:
    nm=re.search(NUM,line[m.end():]);
    if nm:
     val=amount(nm.group(0))
     if val is not None:r['Prim']=val;r['Prim Etiketi']='POLICE TOPLAM KATKI PRIM TUTARI';r['Kanıt']=line[:180];break
 # Validates dates and marks review. No fake "completed" status.
 issues=[]
 if not r['Tür']:issues.append('sigorta türü')
 if not r['Poliçe No']:issues.append('poliçe no')
 if not r['Başlangıç']:issues.append('başlangıç')
 if not r['Bitiş']:issues.append('bitiş')
 if r['Prim'] is None:issues.append('prim')
 basetype=(r['Tür'] or '').split(' (')[0]
 if basetype in ('TRAFİK SİGORTASI','KASKO POLİÇESİ','GENİŞLETİLMİŞ KASKO POLİÇESİ','YEŞİL KART SİGORTASI') and not r['Plaka']:issues.append('plaka')
 try:
  if r['Başlangıç'] and r['Bitiş'] and datetime.strptime(r['Bitiş'],'%d.%m.%Y')<datetime.strptime(r['Başlangıç'],'%d.%m.%Y'):issues.append('tarih sırası')
 except ValueError:issues.append('tarih biçimi')
 if r['Belge']!='ANA POLİÇE':issues.append('zeyil/iptal tutarını teyit et')
 if r['Prim Etiketi'] and 'BRUT PRIM' in r['Prim Etiketi']:issues.append('brüt primi teyit et')
 r['Kontrol']='KONTROL GEREKLİ' if issues else 'OTOMATİK ADAY'
 r['Not']='; '.join(issues) if issues else 'Otomatik çıkarıldı; belge ile son kontrol önerilir'
 return r

def dateobj(s):
 try:return datetime.strptime(s,'%d.%m.%Y') if s else None
 except:return None

def export(rows,output):
 wb=Workbook.create()
 sh=wb.worksheets.add('EXCEL AKTARIM')
 headers=['Sigorta Türü','Poliçe No','Plaka','Başlangıç Tarihi','Bitiş Tarihi','Sigorta Tutarı','Kaynak PDF','Durum']
 sh.get_range('A1:H1').values=[headers]
 sh.get_range('A1:H1').format={'fill':'#17324A','font':{'color':'#FFFFFF','bold':True},'row_height':34,'wrap_text':True}
 values=[]
 for r in rows:values.append([r['Tür'],r['Poliçe No'],r['Plaka'],dateobj(r['Başlangıç']),dateobj(r['Bitiş']),r['Prim'],r['Dosya'],r['Kontrol']])
 if values:sh.get_range(f'A2:H{len(values)+1}').values=values
 for c,w in zip('ABCDEFGH',[44,22,19,20,20,20,58,34]):sh.get_range(f'{c}:{c}').format.column_width=w
 if rows:
  sh.get_range(f'D2:E{len(rows)+1}').set_number_format('dd.mm.yyyy')
  sh.get_range(f'F2:F{len(rows)+1}').set_number_format('#,##0.00')
  sh.get_range(f'A2:H{len(rows)+1}').format.row_height=24
  sh.freeze_panes.freeze_rows(1)
  for idx,r in enumerate(rows,2):
   if 'METİN YOK' in r['Kontrol']:sh.get_range(f'H{idx}').format.fill='#FCA5A5'
   elif r['Kontrol']!='OTOMATİK ADAY':sh.get_range(f'H{idx}').format.fill='#FDE68A'
  sh.tables.add(f'A1:H{len(rows)+1}',True,'SigortaAktarim')
 log=wb.worksheets.add('KONTROL DETAYI')
 hs=['Kaynak PDF','Belge Niteliği','Kontrol Nedeni','Okunan Prim Etiketi','Metindeki Kanıt','Para Birimi']
 log.get_range('A1:F1').values=[hs]
 if rows:log.get_range(f'A2:F{len(rows)+1}').values=[[r['Dosya'],r['Belge'],r['Not'],r['Prim Etiketi'],r['Kanıt'],r['Para Birimi']] for r in rows]
 log.get_range('A1:F1').format={'fill':'#17324A','font':{'color':'#FFFFFF','bold':True},'row_height':30}
 for c,w in zip('ABCDEF',[56,20,60,38,90,18]):log.get_range(f'{c}:{c}').format.column_width=w
 log.freeze_panes.freeze_rows(1)
 meta=wb.worksheets.add('KULLANIM')
 from collections import Counter
 ct=Counter(x['Kontrol'] for x in rows);be=Counter(x['Belge'] for x in rows)
 meta.get_range('A1:B11').values=[['KONTROL ÖZETİ','ADET'],['Toplam PDF',len(rows)],['Otomatik aday',ct['OTOMATİK ADAY']],['Kontrol gerekli',ct['KONTROL GEREKLİ']],['Metin yok - OCR yapılmadı',ct['METİN YOK - OCR KULLANILMADI']],['Okunamayan PDF',ct['PDF OKUNAMADI']],['Ana poliçe',be['ANA POLİÇE']],['Zeyil',be['ZEYİL']],['İptal',be['İPTAL']],['Kritik','OCR KESİNLİKLE KULLANILMAZ'],['Not','Zeyil/iptal tutarları ana poliçeye eklenmez; kaynak belge üzerinden doğrulayın.']]
 meta.get_range('A1:B1').format={'fill':'#17324A','font':{'color':'#FFFFFF','bold':True}}
 meta.get_range('A:A').format.column_width=35;meta.get_range('B:B').format.column_width=95
 SpreadsheetFile.export_xlsx(wb).save(str(output))

if __name__=='__main__':
 a=argparse.ArgumentParser();a.add_argument('folder');a.add_argument('-o','--output',default='Sigorta_Aktarim.xlsx');args=a.parse_args()
 folder=Path(args.folder);paths=sorted(x for x in folder.rglob('*') if x.is_file() and x.suffix.lower()=='.pdf') if folder.is_dir() else [folder]
 rows=[parse(p) for p in paths];export(rows,args.output)
 from collections import Counter
 print('TOPLAM:',len(rows),'DURUM:',dict(Counter(r['Kontrol'] for r in rows)),'BELGE:',dict(Counter(r['Belge'] for r in rows)))
