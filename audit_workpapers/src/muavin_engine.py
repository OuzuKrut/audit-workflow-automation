from datetime import datetime
import re
from .data_reader import parse_number
from .counter_account import counter_accounts_for_row, CounterAccountReviewRequired

OUTPUT_COLUMNS=["Kayıt No","Kebir","Hesap Kodu","Hesap Adı","Fiş Tarihi","Fiş Numarası","Fiş Türü","Açıklama","Borç","Alacak","Bakiye","Tutar","Fiş Tipi","Fatura No","Karşı Hesap"]
OUTPUT_KEYS=["record_no","kebir","account_code","account_name","date","voucher_no","voucher_type","description","debit","credit","balance","amount","voucher_class","invoice_no","counter_account"]
def parse_date(value):
    if isinstance(value,datetime): return value
    if value is None:return None
    s=str(value).strip()
    for fmt in ("%d.%m.%Y %H:%M:%S","%d.%m.%Y","%Y-%m-%d %H:%M:%S"):
        try:return datetime.strptime(s,fmt)
        except ValueError:pass
    return value
def running_balances(rows):
    """Calculate amount and a balance that resets whenever the adjacent account code changes."""
    result=[]; previous_code=None; previous_balance=0.0
    for source in rows:
        row=dict(source)
        amount=float(row["debit"])-float(row["credit"])
        code=row.get("account_code")
        balance=previous_balance+amount if code==previous_code else amount
        row["amount"]=amount; row["balance"]=balance
        previous_code=code; previous_balance=balance
        result.append(row)
    return result
def build_muavins(headers,source_rows,mapping,accounts,source_path=None):
    def value(values,key):
        idx=mapping.get(key)
        return values[idx] if idx is not None and idx<len(values) else None
    all_rows=[]; source_counts={str(a):0 for a in accounts}; closing_counts={str(a):0 for a in accounts}
    for excel_row,values in enumerate(source_rows,start=3):
        code=str(value(values,"account_code") or "").strip()
        kebir=code.split(".")[0]
        description=str(value(values,"description") or "")
        if kebir in source_counts: source_counts[kebir]+=1
        if re.search("KAPANIŞ FİŞİ",description,re.IGNORECASE):
            if kebir in closing_counts: closing_counts[kebir]+=1
            continue
        debit=parse_number(value(values,"debit")); credit=parse_number(value(values,"credit"))
        voucher=value(values,"voucher_no")
        voucher_text=str(voucher or "").strip()
        voucher_no=int(voucher_text) if voucher_text.isdigit() else voucher
        all_rows.append({"record_no":excel_row-2,"kebir":kebir,"account_code":code,"account_name":value(values,"account_name"),"date":parse_date(value(values,"date")),"voucher_no":voucher_no,"voucher_type":value(values,"voucher_type"),"description":description,"debit":debit,"credit":credit,"voucher_class":value(values,"voucher_class"),"invoice_no":value(values,"invoice_no"),"source_row":excel_row})
    all_rows=running_balances(all_rows)
    groups={}
    for row in all_rows: groups.setdefault(str(row.get("voucher_no") or "").strip(),[]).append(row)
    by_account={str(a):[] for a in accounts}; reviews={str(a):[] for a in accounts}
    for row in all_rows:
        account=row["kebir"]
        if account not in by_account: continue
        try: row["counter_account"]=counter_accounts_for_row(row,groups.get(str(row.get("voucher_no") or "").strip(),[]))
        except CounterAccountReviewRequired as exc:
            row["counter_account"]=""; reviews[account].append({"source_row":row["source_row"],"reason":str(exc)})
        by_account[account].append(row)
    return by_account,source_counts,closing_counts,reviews
