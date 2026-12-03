#!/usr/bin/env python3
"""PDF poliçe envanteri: otomatik aday çıkarma + kuşkulu alanları kontrol listesine alma.
Kullanım: python sigorta_toplu_v2.py PDF_KLASORU -o sonuc.xlsx
"""
import argparse,re,unicodedata
from pathlib import Path
import fitz
from datetime import datetime
from mini_excel import Workbook, SpreadsheetFile
DATE=r'(?<!\d)(\d{2}[./-]\d{2}[./-]\d{4})'
NUM=r'[-+]?(?:\d{1,3}(?:[.,]\d{3})+[.,]\d{2}|\d+[.,]\d{2})'

def clean(s): return s.replace('\u00ad','').replace('\u200b','').replace('\x03',' ').replace('\xa0',' ')
def key(s):
 s=clean(s).replace('İ','I').replace('ı','i').upper()
 return unicodedata.normalize('NFKD',s).encode('ascii','ignore').decode()
def amount(s):
 s=s.strip().replace(' ','')
 if not s:return None
 if ',' in s and '.' in s: sep=',' if s.rfind(',')>s.rfind('.') else '.'
 elif ',' in s:sep=','
 else:sep='.'
 parts=s.split(sep)
 if len(parts[-1])!=2:return None
 try:return float(''.join(parts[:-1]).replace('.','').replace(',','')+'.'+parts[-1])
 except:return None

def line_match(lines,pattern,value_pattern,limit=200):
 for line in lines:
  m=re.search(pattern,key(line),re.I)
  if m:
   tail=line[m.end():][:limit]
   val=re.search(value_pattern,tail,re.I)
   if val:return val.group(1) if val.lastindex else val.group(0),line.strip()[:180]
 return None,None

def get_date(lines,labels):
 for line in lines:
  k=key(line)
  for pat in labels:
   m=re.search(pat,k)
   if m:
    dates=re.findall(DATE,line[m.end():])
    if dates:return dates[0].replace('/','.').replace('-','.'),line.strip()[:180]
 return None,None

def data(path):
 o={'Dosya':path.name,'Tür':None,'Belge':None,'Poliçe No':None,'Plaka':None,'Başlangıç':None,'Bitiş':None,'Prim':None,'Para Birimi':None,'Prim Etiketi':None,'Kontrol':None,'Not':None,'Kanıt':None}
 try:
  with fitz.open(path) as doc:
   if doc.needs_pass:raise Exception('Şifreli PDF')
   texts=[clean(doc[i].get_text(sort=True)) for i in range(min(4,len(doc)))]
 except Exception as e:
  o['Kontrol']='PDF OKUNAMADI';o['Not']=str(e);return o
 front=texts[0] if texts else ''
 full='\n'.join(texts); lines=full.splitlines();kl=key(front[:3500]);kf=key(full)
 if len(full.strip())<80:
  o['Kontrol']='OCR GEREKLİ';o['Not']='İlk sayfalarda seçilebilir metin yok; taranmış/görüntü PDF';return o
 # Product classification (not an assertion based on filename alone)
 if 'DEPREM SIGORTASI' in kl[:800] or 'DASK POLICE' in kl[:600]:o['Tür']='ZORUNLU DEPREM SİGORTASI'
 elif 'SAGLIK' in kl:o['Tür']='SAĞLIK SİGORTASI'
 elif 'ISYER' in kl or 'IS YER' in kl:o['Tür']='İŞYERİ PAKET SİGORTASI'
 elif 'KASKO' in kl:o['Tür']='GENİŞLETİLMİŞ KASKO POLİÇESİ' if 'GENISLETILMIS' in kl else 'KASKO POLİÇESİ'
 elif 'YESILKART' in kl:o['Tür']='YEŞİL KART SİGORTASI'
 elif 'TRAFIK' in kl or 'ZORUNLU MALI SORUMLULUK' in kl:o['Tür']='TRAFİK SİGORTASI'
 elif 'MESLEKI' in kl and 'SORUMLULUK' in kl:o['Tür']='MESLEKİ SORUMLULUK SİGORTASI'
 elif 'SIGORTA' in kl:o['Tür']='DİĞER SİGORTA'
 else:o['Tür']='TÜR KONTROLÜ'
 o['Belge']='ZEYİL / EK BELGE' if any(x in kl[:650] for x in ['ZEYILNAME','ZEYILNAMESI','ZEYIL ','EKBELGESI','EK BELGESI','POLICESI EKI','POLICE EKI','IPTAL EKBELGESI']) else 'ANA POLİÇE'
 if any(x in kl[:500] for x in ['IADE SIGORTA','IPTAL EKBELGESI','SATISTAN DOLAYI IP']):o['Belge']='İADE / İPTAL / ZEYİL'
 # No: avoid "previous policy" labels, and preserve group health format 214074-4
 for line in lines[:115]:
  k=key(line)
  if ('POLICE NO' in k or 'POLICE NUMARASI' in k or 'DASK POLICE NO' in k) and not any(x in k for x in ['ONCEKI POLICE','ESKI POLICE','SIGORTA SIRKETI POLICE NO','SBM POLICE NO']):
   m=re.search(r'(?:POL[Iİ]ÇE|POLICE)(?:\s+(?:NO|NUMARASI))\s*:?\s*:?\s*(\d{6,15}(?:[\u00ad-]\d+)?)',clean(line),re.I)
   if not m:
    mt=re.search(r'(?<!\d)(\d{6,15}(?:-\d+)?)(?!\d)',line)
    if mt and not ('MUSTERI' in k and 'ACENTE' in k):m=mt
   if m:
    o['Poliçe No']=m.group(1).replace('\u00ad','');break
 if not o['Poliçe No']:
  # filename only if clear numeric identity; mark as candidate
  m=re.match(r'^(\d{8,15})(?:[_\-.]|$)',path.name)
  if m:o['Poliçe No']=m.group(1);o['Not']='Poliçe numarası dosya adından aday olarak alındı; doğrulayın'
 # generic plates only for motor products
 if o['Tür'] in ('GENİŞLETİLMİŞ KASKO POLİÇESİ','KASKO POLİÇESİ','TRAFİK SİGORTASI','YEŞİL KART SİGORTASI'):
  pp=r'(?<!\d)(0?\d{2})\s*([A-ZÇĞİÖŞÜ]{1,3})\s*(\d{2,5})(?!\d)'
  for line in lines[:150]:
   k=key(line)
   if 'PLAKA' in k:
    m=re.search(pp,line.upper())
    if m:o['Plaka']=m.group(1)[-2:]+m.group(2)+m.group(3);break
  if not o['Plaka']:
   m=re.search(pp,front.upper())
   if m:o['Plaka']=m.group(1)[-2:]+m.group(2)+m.group(3)
 # explicit dates; for matrix headings use manual review rather than guessing
 o['Başlangıç'],_=get_date(lines[:130],[r'POLICE BASLANGIC TARIHI',r'^\s*BASLANGIC TARIHI',r'^\s*BASLAMA TARIHI',r'^\s*BASLANGIC-BITIS TARIHI',r'^\s*BASLANGIC\s*:'])
 o['Bitiş'],_=get_date(lines[:130],[r'POLICE BITIS TARIHI',r'^\s*BITIS TARIHI',r'^\s*BITIS\s*:'])
 # same line starts/ends: set end from heading
 for line in lines[:90]:
  if re.search('BASLA',key(line)) and re.search('BITIS',key(line)):
   dates=re.findall(DATE,line)
   if len(dates)>=2:
    o['Başlangıç']=dates[0].replace('/','.').replace('-','.');o['Bitiş']=dates[1].replace('/','.').replace('-','.');break
 # premium select with product-aware authoritative labels
 currency='USD' if 'BEDEL (USD)' in kf or 'NET PRIM (USD)' in kf else 'TL'
 o['Para Birimi']=currency
 labels=['TOPLAM ODENECEK PRIM','ODENECEK PRIM','ODENECEK TUTAR','TOPLAM BRUT PRIM','BRUT PRIM','POLICE PRIMI','ZEYIL TOPLAM KATKI PRIM TUTARI','POLICE TOPLAM KATKI PRIM TUTARI','IPTAL EDILEN PRIM TUTARI']
 if o['Belge']!='ANA POLİÇE':
  labels=['ZEYIL TOPLAM KATKI PRIM TUTARI','IPTAL EDILEN PRIM TUTARI','TOPLAM ODENECEK PRIM','ODENECEK PRIM','ODENECEK TUTAR','TOPLAM BRUT PRIM','BRUT PRIM','POLICE PRIMI']
 if o['Tür']=='SAĞLIK SİGORTASI' and o['Belge']=='ANA POLİÇE':labels=['TOPLAM ODENECEK PRIM','ODENECEK PRIM','POLICE TOPLAM KATKI PRIM TUTARI','TOPLAM PRIM','TOPLAM BRUT PRIM','BRUT PRIM']
 for label in labels:
  for line in lines:
   k=key(line)
   m=re.search(r'\b'+label+r'\b',k)
   if not m:continue
   # preserve original matched position (ASCII decomposition gives same length for most chars)
   after=line[m.end():]
   cand=re.search(NUM,after)
   if cand:
    val=amount(cand.group(0))
    if val is not None:
     o['Prim']=val;o['Prim Etiketi']=label;o['Kanıt']=line.strip()[:185];break
  if o['Prim'] is not None:break
 # some 0-valued endorsements are legitimate; never imply this is policy gross premium
 missing=[k for k in ['Tür','Poliçe No','Başlangıç','Bitiş','Prim'] if not o[k] and o[k]!=0]
 if o['Tür'] in ['TÜR KONTROLÜ','DİĞER SİGORTA']:missing.append('poliçe türü doğrulama')
 if o['Tür'] in ('GENİŞLETİLMİŞ KASKO POLİÇESİ','KASKO POLİÇESİ','TRAFİK SİGORTASI','YEŞİL KART SİGORTASI') and not o['Plaka']:missing.append('Plaka')
 reasons=[]
 if missing:reasons+=['Eksik: '+', '.join(missing)]
 if o['Belge']!='ANA POLİÇE':reasons+=['Zeyil/iptal: prim ana poliçe tutarı olmayabilir']
 if o['Prim Etiketi'] and o['Prim Etiketi'] in ('POLICE TOPLAM KATKI PRIM TUTARI','IPTAL EDILEN PRIM TUTARI','ZEYIL TOPLAM KATKI PRIM TUTARI'):reasons+=['Prim alanının muhasebesel anlamı kontrol edilmeli']
 if o['Not']:reasons.append(o['Not'])
 if o['Başlangıç'] and o['Bitiş']:
  try:
   a=datetime.strptime(o['Başlangıç'],'%d.%m.%Y');b=datetime.strptime(o['Bitiş'],'%d.%m.%Y')
   if b<a:reasons+=['Bitiş başlangıçtan önce: kontrol']
  except:reasons+=['Tarih formatı kontrol']
 o['Kontrol']='KONTROL GEREKLİ' if reasons else 'ADAY / GÖZDEN GEÇİR'
 o['Not']='; '.join(reasons) if reasons else 'Otomatik çıkarım; muhasebe kaydı öncesi doğrulayın'
 return o

def export(records,out):
 wb=Workbook.create();sh=wb.worksheets.add('Tüm Belgeler')
 headers=['Kaynak PDF','Sigorta Türü','Belge Niteliği','Poliçe No','Plaka','Başlangıç','Bitiş','Prim Tutarı','Para Birimi','Bulunan Prim Alanı','Kontrol Durumu','Kontrol Açıklaması','Prim Kanıt Satırı']
 keys=['Dosya','Tür','Belge','Poliçe No','Plaka','Başlangıç','Bitiş','Prim','Para Birimi','Prim Etiketi','Kontrol','Not','Kanıt']
 sh.get_range('A1:M1').values=[headers]
 if records:sh.get_range(f'A2:M{len(records)+1}').values=[[r.get(k) for k in keys] for r in records]
 sh.get_range('A1:M1').format={'fill':'#12334E','font':{'bold':True,'color':'#FFFFFF'},'row_height':38,'wrap_text':True}
 widths=[48,33,25,22,16,17,17,20,16,33,26,65,65]
 for i,w in enumerate(widths):sh.get_range(f'{chr(65+i)}:{chr(65+i)}').format.column_width=w
 if records:
  sh.get_range(f'H2:H{len(records)+1}').set_number_format('#,##0.00')
  sh.get_range(f'A2:M{len(records)+1}').format.row_height=23
  for i,r in enumerate(records,2):
   if r['Kontrol'] in ('OCR GEREKLİ','PDF OKUNAMADI'):sh.get_range(f'K{i}').format.fill='#FECACA'
   elif r['Kontrol']=='KONTROL GEREKLİ':sh.get_range(f'K{i}').format.fill='#FDE68A'
  sh.freeze_panes.freeze_rows(1)
  sh.tables.add(f'A1:M{len(records)+1}',True,'PolicyReview')
 chk=wb.worksheets.add('İncelenecekler')
 subset=[r for r in records if r['Kontrol']!='ADAY / GÖZDEN GEÇİR']
 chk.get_range('A1:E1').values=[['Kaynak PDF','Belge Niteliği','Sorun','Mevcut Prim','Para Birimi']]
 if subset:chk.get_range(f'A2:E{len(subset)+1}').values=[[r['Dosya'],r['Belge'],r['Not'],r['Prim'],r['Para Birimi']] for r in subset]
 chk.get_range('A1:E1').format={'fill':'#12334E','font':{'bold':True,'color':'#FFFFFF'}}
 for c,w in [('A',50),('B',26),('C',95),('D',20),('E',18)]:chk.get_range(f'{c}:{c}').format.column_width=w
 summary=wb.worksheets.add('Özet')
 from collections import Counter
 counts=Counter(r['Kontrol'] for r in records)
 summary.get_range('A1:B7').values=[['METRİK','ADET'],['Toplam PDF',len(records)],['OCR gereken',counts['OCR GEREKLİ']],['Diğer kontrol gerektiren',counts['KONTROL GEREKLİ']],['Otomatik aday',counts['ADAY / GÖZDEN GEÇİR']],['PDF okunamadı',counts['PDF OKUNAMADI']],['NOT','Zeyil/iptal primlerini ana poliçe primleriyle toplamayın.']]
 summary.get_range('A1:B1').format={'fill':'#12334E','font':{'bold':True,'color':'#FFFFFF'}}
 summary.get_range('A:A').format.column_width=36; summary.get_range('B:B').format.column_width=85
 SpreadsheetFile.export_xlsx(wb).save(str(out))

if __name__=='__main__':
 p=argparse.ArgumentParser();p.add_argument('folder');p.add_argument('-o','--output',default='sigorta_tum_belgeler.xlsx');args=p.parse_args()
 f=Path(args.folder);paths=[f] if f.is_file() else sorted(x for x in f.rglob('*') if x.suffix.lower()=='.pdf')
 rows=[data(x) for x in paths];export(rows,Path(args.output))
 from collections import Counter
 print(len(rows),Counter(x['Kontrol'] for x in rows))
