from math import isclose
from decimal import Decimal
COMPARE={"Kebir":"kebir","Hesap Kodu":"account_code","Hesap Adı":"account_name","Fiş Tarihi":"date","Fiş Numarası":"voucher_no","Borç":"debit","Alacak":"credit","Bakiye":"balance","Tutar":"amount","Karşı Hesap":"counter_account"}
NUMERIC={"Borç","Alacak","Bakiye","Tutar"}
def normalize_counter(value):
    if value is None: return ""
    if isinstance(value,(int,float)):
        d=Decimal(str(value))
        if d==d.to_integral_value(): return str(int(d))
        whole=int(d); frac=d-Decimal(whole)
        digits=format(frac,"f").split(".",1)[1].rstrip("0")
        # Excel may coerce a comma-separated three-digit Kebir list into a decimal.
        if 1<=len(digits)<=3: return f"{whole},{digits.ljust(3,'0')}"
        return str(value)
    s=str(value).strip()
    if s.endswith(".0") and s.replace(".","",1).isdigit(): s=s[:-2]
    return s
def equal(field,a,b,tolerance=0.005):
    if field=="Karşı Hesap": return normalize_counter(a)==normalize_counter(b)
    if field in NUMERIC:
        try: return isclose(float(a or 0),float(b or 0),rel_tol=0,abs_tol=tolerance)
        except (TypeError,ValueError): return a==b
    if field=="Fiş Tarihi" and hasattr(a,"date") and hasattr(b,"date"): return a.date()==b.date()
    return str(a or "").strip()==str(b or "").strip()
def compare_rows(generated,gold):
    mismatches=[]; exact=0
    for i in range(max(len(generated),len(gold))):
        g=generated[i] if i<len(generated) else None; s=gold[i] if i<len(gold) else None; diffs=[]
        for field,key in COMPARE.items():
            a=g.get(key) if g else None; b=s.get(key) if s else None
            if not equal(field,a,b): diffs.append((field,a,b))
        if diffs: mismatches.append({"row":i+1,"generated":g,"gold":s,"diffs":diffs})
        else: exact+=1
    return {"generated_rows":len(generated),"gold_rows":len(gold),"match_count":exact,"mismatch_count":len(mismatches),"mismatches":mismatches}
