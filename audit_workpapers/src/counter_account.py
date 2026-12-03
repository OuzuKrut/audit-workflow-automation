from collections import OrderedDict
class CounterAccountReviewRequired(ValueError): pass
def _positive(value):
    try: return float(value or 0)>0
    except (TypeError,ValueError): return False
def counter_accounts_for_row(row,voucher_rows,*,voucher_key="voucher_no"):
    d,c=_positive(row.get("debit",0)),_positive(row.get("credit",0))
    if d==c: raise CounterAccountReviewRequired("COUNTER_ACCOUNT_REVIEW_REQUIRED: both sides positive or both zero")
    if not row.get(voucher_key): raise CounterAccountReviewRequired("COUNTER_ACCOUNT_REVIEW_REQUIRED: missing voucher number")
    wanted="credit" if d else "debit"
    values=OrderedDict()
    for other in voucher_rows:
        if other is row or other.get(voucher_key)!=row.get(voucher_key): continue
        if _positive(other.get(wanted,0)):
            kebir=other.get("kebir")
            if kebir is not None and str(kebir).strip(): values.setdefault(str(kebir).strip(),None)
    return ",".join(values.keys())
def add_counter_accounts(rows,*,voucher_key="voucher_no"):
    grouped={}
    for row in rows: grouped.setdefault(row.get(voucher_key),[]).append(row)
    out=[]
    for row in rows:
        item=dict(row)
        item["counter_account"]=counter_accounts_for_row(row,grouped.get(row.get(voucher_key),[]),voucher_key=voucher_key)
        out.append(item)
    return out
