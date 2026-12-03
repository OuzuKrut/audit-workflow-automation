from pathlib import Path
import json,logging,re,subprocess
import pandas as pd
from openpyxl import load_workbook,Workbook
from openpyxl.styles import Font,PatternFill
from openpyxl.comments import Comment
from config import PROJECT_ROOT,SOURCE_ROOT,DATA_GLOB,GOLD_RELATIVE,ACCOUNTS,YEAR
from src.data_reader import read_journal,map_columns
from src.muavin_engine import build_muavins,OUTPUT_COLUMNS,OUTPUT_KEYS
from src.muavin_validator import equal,normalize_counter

FIELDS=[("Kayıt No","record_no"),("Kebir","kebir"),("Hesap Kodu","account_code"),("Hesap Adı","account_name"),("Fiş Tarihi","date"),("Fiş Numarası","voucher_no"),("Açıklama","description"),("Borç","debit"),("Alacak","credit"),("Bakiye","balance"),("Tutar","amount"),("Karşı Hesap","counter_account")]
def apply_excel_com(path):
    script=PROJECT_ROOT/"src"/"excel_presentation.ps1"
    result=subprocess.run(["powershell","-NoProfile","-ExecutionPolicy","Bypass","-File",str(script),str(path)],capture_output=True,text=True,encoding="utf-8",timeout=120)
    if result.returncode: raise RuntimeError(f"Excel COM formatting failed: {result.stderr or result.stdout}")
    return json.loads(result.stdout.strip().splitlines()[-1])
def write_debug(path,rows,account):
    wb=Workbook(); ws=wb.active; ws.title=f"{account} Muavin"; ws.sheet_view.showGridLines=False
    ws.append(OUTPUT_COLUMNS)
    header_font=Font(name="Times New Roman",size=11,bold=True,color="000000")
    normal_font=Font(name="Times New Roman",size=11,bold=False,color="000000")
    total_font=Font(name="Times New Roman",size=11,bold=True,color="000000")
    for cell in ws[1]:
        cell.font=header_font
        cell.fill=PatternFill(fill_type=None)
    for table_name in list(ws.tables):
        del ws.tables[table_name]
    for row in rows:
        ws.append([row.get(k) for k in OUTPUT_KEYS])
        idx=ws.max_row
        for col in range(1,16):
            cell=ws.cell(idx,col); cell.font=normal_font
            if isinstance(cell.value,str): cell.data_type="s"
        ws.cell(idx,5).number_format="dd.mm.yyyy"
        for col in range(9,13): ws.cell(idx,col).number_format="#,##0.00;[Red]-#,##0.00"
        ws.cell(idx,15).number_format="@"
    last_data=ws.max_row; total_row=last_data+1
    for col in range(1,16): ws.cell(total_row,col).font=normal_font
    ws.cell(total_row,7,"TOPLAM").font=total_font
    debit=round(sum(float(r["debit"] or 0) for r in rows),2)
    credit=round(sum(float(r["credit"] or 0) for r in rows),2)
    difference=round(debit-credit,2)
    for col,value,label in ((9,debit,"Toplam Borç"),(10,credit,"Toplam Alacak"),(11,difference,"Toplam Borç - Toplam Alacak")):
        cell=ws.cell(total_row,col,value); cell.font=total_font; cell.number_format="#,##0.00;[Red]-#,##0.00"; cell.comment=Comment(label,"AuditWorkpaper Pipeline")
    ws.freeze_panes="A2"; ws.auto_filter.ref=f"A1:O{last_data}"
    for table_name in list(ws.tables): del ws.tables[table_name]
    wb.save(path)
    com=apply_excel_com(path)
    check=load_workbook(path,read_only=False,data_only=False); sheet=check[f"{account} Muavin"]
    body_bold=any(sheet.cell(r,c).font.bold for r in range(2,last_data+1) for c in range(1,16))
    fonts_ok=all(sheet.cell(r,c).font.name=="Times New Roman" and sheet.cell(r,c).font.sz==11 for r in range(1,total_row+1) for c in range(1,16))
    header_plain=all(sheet.cell(1,c).fill.fill_type is None and sheet.cell(1,c).font.color and sheet.cell(1,c).font.color.type=="rgb" and sheet.cell(1,c).font.color.rgb in ("FF000000","00000000") for c in range(1,16))
    totals_bold=all(sheet.cell(total_row,c).font.bold and sheet.cell(total_row,c).font.name=="Times New Roman" and sheet.cell(total_row,c).font.sz==11 for c in (9,10,11))
    date_ok=last_data<2 or (hasattr(sheet["E2"].value,"year") and com.get("DateFormatCorrect",False))
    numeric_ok=all(isinstance(sheet.cell(r,c).value,(int,float)) for r in range(2,last_data+1) for c in (9,10,11,12))
    counter_ok=last_data<2 or all(sheet.cell(r,15).number_format=="@" and (sheet.cell(r,15).value is None or isinstance(sheet.cell(r,15).value,str)) for r in range(2,last_data+1))
    totals_ok=all(isinstance(sheet.cell(total_row,c).value,(int,float)) for c in (9,10,11)) and round(sheet.cell(total_row,11).value,2)==round(sheet.cell(total_row,9).value-sheet.cell(total_row,10).value,2)
    no_tables=len(sheet.tables)==0
    sheet_name_ok=sheet.title==f"{account} Muavin"
    check.close()
    info={"sheet_name_correct":sheet_name_ok,"header_plain":header_plain,"no_excel_tables":no_tables,"font_times_new_roman_11":fonts_ok,"subtotal_bold":totals_bold,"excel_com":com.get("ExcelCOM",False),"autofit":com.get("AutoFit",False),"gridlines_disabled":com.get("GridlinesDisabled",False),"dates_short_date":date_ok,"financial_cells_numeric":numeric_ok and com.get("FinancialFormatCorrect",False),"counter_account_text":counter_ok,"totals_created":totals_ok,"body_rows_not_bold":not body_bold,"debit_total":debit,"credit_total":credit,"balance_difference":difference,"formatting_status":"PASS" if all((sheet_name_ok,header_plain,no_tables,fonts_ok,totals_bold,com.get("ExcelCOM"),com.get("AutoFit"),com.get("GridlinesDisabled"),date_ok,numeric_ok,counter_ok,totals_ok,not body_bold)) else "FAILED"}
    return info
def read_gold(ws):
    result=[]
    for values in ws.iter_rows(min_row=2,max_col=15,values_only=True):
        if values[0] is None: continue
        result.append(dict(zip(OUTPUT_KEYS,values)))
    return result
def fis_tipi_candidate(gold,account):
    if account!="100": return {"tested":False,"accuracy":None,"matches":0,"rows":len(gold),"status":"N/A - no rule applied"}
    matches=0
    for row in gold:
        debit=float(row.get("debit") or 0); credit=float(row.get("credit") or 0)
        predicted="Nakit Tahsilat" if debit>0 and credit==0 else ("Nakit Ödeme" if credit>0 and debit==0 else None)
        actual=row.get("voucher_class")
        if predicted==actual: matches+=1
    accuracy=matches/len(gold) if gold else 0
    return {"tested":True,"accuracy":accuracy,"matches":matches,"rows":len(gold),"status":f"WARNING - not populated; {len(gold)-matches} gold exception(s)" if accuracy>=0.98 else "WARNING - candidate rule not applied"}
def validate(account,rows,gold,path,closing_checks,formatting,fis_tipi):
    count=max(len(rows),len(gold)); field_matches={name:0 for name,_ in FIELDS}; multi_count=multi_match=0; blank_mismatch=0; detail=[]; row_matches=0
    for i in range(count):
        generated=rows[i] if i<len(rows) else None; standard=gold[i] if i<len(gold) else None; diffs=[]
        if generated is not None and "," in str(generated.get("counter_account") or ""): multi_count+=1
        for label,key in FIELDS:
            if generated is None or standard is None: ok=False; actual=generated.get(key) if generated else None; expected=standard.get(key) if standard else None
            else: actual=generated.get(key); expected=standard.get(key); ok=equal(label,actual,expected)
            if ok: field_matches[label]+=1
            else:
                diffs.append(label)
                if label=="Karşı Hesap" and (not normalize_counter(actual) or not normalize_counter(expected)): blank_mismatch+=1
                detail.append([i+1,label,actual,expected,generated.get("source_row") if generated else None])
            if label=="Karşı Hesap" and ok and generated is not None and "," in str(generated.get(key) or ""): multi_match+=1
        if not diffs: row_matches+=1
    field_accuracy={name:(field_matches[name]/count if count else 0) for name,_ in FIELDS}
    status=len(rows)==len(gold) and row_matches==count and blank_mismatch==0 and formatting["formatting_status"]=="PASS"
    wb=Workbook(); summary=wb.active; summary.title="Summary"
    summary.append(["ACCOUNT",account]); summary.append(["GENERATED ROWS",len(rows)]); summary.append(["GOLD ROWS",len(gold)])
    summary.append(["ALL FIELD ROW MATCH",row_matches]); summary.append(["MISMATCH COUNT",count-row_matches]); summary.append(["BLANK COUNTER MISMATCH",blank_mismatch])
    for label,value in closing_checks.items(): summary.append([label,value])
    for name,_ in FIELDS: summary.append([f"{name} MATCH COUNT",field_matches[name]]); summary.append([f"{name} ACCURACY",field_accuracy[name]])
    summary.append(["MULTI-COUNTER COUNT",multi_count]); summary.append(["MULTI-COUNTER EXACT MATCH",multi_match]); summary.append(["MULTI-COUNTER ACCURACY",multi_match/multi_count if multi_count else 1])
    summary.append(["FIŞ TİPİ CANDIDATE MATCH",fis_tipi["matches"] if fis_tipi["tested"] else "N/A"]); summary.append(["FIŞ TİPİ CANDIDATE ACCURACY",fis_tipi["accuracy"] if fis_tipi["tested"] else "N/A"]); summary.append(["FIŞ TİPİ CANDIDATE STATUS",fis_tipi["status"]])
    for key,value in formatting.items(): summary.append([key.upper(),value])
    summary.append(["STATUS","PASS" if status else "FAILED"])
    mismatches=wb.create_sheet("Mismatches"); mismatches.append(["Output row","Field","Generated","Gold","Source row"])
    for item in detail: mismatches.append(item)
    wb.save(path)
    return {"row_matches":row_matches,"mismatch_count":count-row_matches,"field_matches":field_matches,"field_accuracy":field_accuracy,"multi_count":multi_count,"multi_match":multi_match,"multi_accuracy":multi_match/multi_count if multi_count else 1,"blank_mismatch":blank_mismatch,"status":"PASS" if status else "FAILED"}
def main():
    for d in ("logs","reports","output/debug","intermediate/muavin"):(PROJECT_ROOT/d).mkdir(parents=True,exist_ok=True)
    logging.basicConfig(filename=PROJECT_ROOT/"logs"/"stage01_muavin.log",level=logging.INFO,format="%(asctime)s %(message)s",encoding="utf-8",force=True)
    source=SOURCE_ROOT/DATA_GLOB
    if not source.exists():
        candidates=sorted(SOURCE_ROOT.glob("DATA_*.xlsx"))
        if len(candidates)!=1: raise FileNotFoundError(f"Expected one DATA_*.xlsx source in {SOURCE_ROOT}; found {len(candidates)}")
        source=candidates[0]
    sheet,headers,source_rows,sheet_info=read_journal(source); mapping=map_columns(headers); gold_path=SOURCE_ROOT/GOLD_RELATIVE
    required=("account_code","description","voucher_no","date","debit","credit")
    missing=[name for name in required if mapping.get(name) is None]
    if missing: raise ValueError(f"Missing required journal columns: {missing}")
    if not gold_path.exists(): raise FileNotFoundError(f"Gold standard missing: {gold_path}")
    logging.info("[1/7] DATA bulundu: %s",source); logging.info("[2/7] Kolon mapping tamamlandı: %s",mapping)
    generated,source_counts,closing_counts,reviews=build_muavins(headers,source_rows,mapping,ACCOUNTS,source)
    description_index=mapping["description"]; raw_closing_total=sum(1 for values in source_rows if re.search("KAPANIŞ FİŞİ",str(values[description_index] or ""),re.IGNORECASE))
    logging.info("[3/7] 100 ve 102 kayıtları filtrelendi"); logging.info("[4/7] Kapanış fişleri çıkarıldı; removed=%s",closing_counts)
    logging.info("[5/7] Karşı Hesap üretildi; review_counts=%s",{a:len(x) for a,x in reviews.items()})
    gold_book=load_workbook(gold_path,read_only=True,data_only=True); summaries=[]
    for raw_account in ACCOUNTS:
        account=str(raw_account); rows=generated[account]; gold=read_gold(gold_book[f"{account} Muavin"])
        final_closing=sum(1 for row in rows if re.search("KAPANIŞ FİŞİ",str(row.get("description") or ""),re.IGNORECASE))
        account_raw_closing=sum(1 for values in source_rows if str(values[mapping["account_code"]] or "").strip().split(".")[0]==account and re.search("KAPANIŞ FİŞİ",str(values[description_index] or ""),re.IGNORECASE))
        closing_checks={"CLOSING ENTRIES IN SOURCE (ALL ACCOUNTS)":raw_closing_total,"CLOSING ENTRIES IN SOURCE FOR ACCOUNT":account_raw_closing,"CLOSING ENTRIES REMOVED":closing_counts[account],"CLOSING ENTRIES REMAINING IN FINAL MUAVIN":final_closing,"CLOSING ZERO CHECK":final_closing==0,"CLOSING FILTER CHECK":"PASS" if account_raw_closing==closing_counts[account] and final_closing==0 else "FAILED"}
        frame=pd.DataFrame([{col:row.get(key) for col,key in zip(OUTPUT_COLUMNS,OUTPUT_KEYS)} for row in rows],columns=OUTPUT_COLUMNS)
        frame["Karşı Hesap"]=frame["Karşı Hesap"].astype("string")
        frame.to_parquet(PROJECT_ROOT/"intermediate"/"muavin"/f"{YEAR}_{account}_muavin.parquet",index=False,engine="pyarrow")
        formatting=write_debug(PROJECT_ROOT/"output"/"debug"/f"{account}_Muavin_DEBUG.xlsx",rows,account)
        fis_tipi=fis_tipi_candidate(gold,account)
        result=validate(account,rows,gold,PROJECT_ROOT/"reports"/f"{account}_muavin_validation.xlsx",closing_checks,formatting,fis_tipi)
        debit=formatting["debit_total"]; credit=formatting["credit_total"]; diff=formatting["balance_difference"]
        summaries.append({"ACCOUNT":account,"DATA ACCURACY":f"{result['row_matches']/max(1,len(rows),len(gold)):.2%}","SOURCE ROWS":source_counts[account],"CLOSING ENTRIES IN SOURCE (ALL ACCOUNTS)":raw_closing_total,"CLOSING ENTRIES IN SOURCE FOR ACCOUNT":account_raw_closing,"CLOSING ENTRIES REMOVED":closing_counts[account],"CLOSING ENTRIES REMAINING IN FINAL MUAVIN":final_closing,"CLOSING FILTER CHECK":closing_checks["CLOSING FILTER CHECK"],"FINAL ROWS":len(rows),"BAKIYE MATCH COUNT":result["field_matches"]["Bakiye"],"BAKIYE ACCURACY":f"{result['field_accuracy']['Bakiye']:.2%}","TUTAR MATCH COUNT":result["field_matches"]["Tutar"],"TUTAR ACCURACY":f"{result['field_accuracy']['Tutar']:.2%}","COUNTER ACCOUNT EXACT MATCH":result["field_matches"]["Karşı Hesap"],"COUNTER ACCOUNT ACCURACY":f"{result['field_accuracy']['Karşı Hesap']:.2%}","MULTI-COUNTER COUNT":result["multi_count"],"MULTI-COUNTER ACCURACY":f"{result['multi_accuracy']:.2%}","FİŞ TİPİ ACCURACY":f"{fis_tipi['accuracy']:.2%}" if fis_tipi["tested"] else "N/A (not populated)","FİŞ TİPİ STATUS":fis_tipi["status"],"BORÇ TOTAL":debit,"ALACAK TOTAL":credit,"TOTAL BALANCE DIFFERENCE":diff,"EXCEL FORMATTING STATUS":formatting["formatting_status"],"AUTOFIT APPLIED":formatting["autofit"],"GRIDLINES DISABLED":formatting["gridlines_disabled"],"TOTALS CREATED":formatting["totals_created"],"MISMATCH COUNT":result["mismatch_count"],"STATUS":"PASS" if result["status"]=="PASS" and not reviews[account] and closing_checks["CLOSING FILTER CHECK"]=="PASS" else "FAILED"})
        logging.info("[%s/7] %s gold validation complete: %s",6 if account=="100" else 7,account,summaries[-1])
    gold_book.close()
    text="STAGE 1 — MUAVİN ENGINE\nGold standard workbook: "+str(gold_path)+"\nGold account sheets compared independently (100 to 100, 102 to 102).\nDATA workbook sheets examined: "+json.dumps(sheet_info,ensure_ascii=False)+"\nPresentation: Excel COM AutoFit, short date, numeric financial formats, text counter-account, totals, hidden gridlines.\nFiş Tipi direction candidate for 100 tested against every gold row; candidate values are not written because the source field is absent and exceptions exist.\n\n"+"\n".join(json.dumps(row,ensure_ascii=False) for row in summaries)
    all_pass=all(row["STATUS"]=="PASS" and row["CLOSING FILTER CHECK"]=="PASS" and row["CLOSING ENTRIES REMAINING IN FINAL MUAVIN"]==0 for row in summaries)
    text+="\n\nSTAGE 1 STATUS: "+("PASS" if all_pass else "FAILED")
    (PROJECT_ROOT/"reports"/"muavin_validation_summary.txt").write_text(text,encoding="utf-8")
    logging.info("Stage 1 status: %s","PASS" if all_pass else "FAILED")
    print(text)
    return 0 if all_pass else 2
if __name__=="__main__": raise SystemExit(main())



