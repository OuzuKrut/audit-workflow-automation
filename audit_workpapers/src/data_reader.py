from openpyxl import load_workbook
import re
import unicodedata
class BalanceSourceUnresolved(RuntimeError):
    def __init__(self, searched):
        self.searched = searched
        super().__init__("BALANCE_SOURCE_UNRESOLVED")
def norm(value):
    text = str(value or "").casefold().replace("ı", "i").replace("İ", "i")
    text = "".join(ch for ch in unicodedata.normalize("NFKD", text) if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", "", text)
def parse_number(value):
    if value is None or value == "": return 0.0
    if isinstance(value, (int,float)): return float(value)
    s=str(value).strip().replace(" ","")
    if "," in s and "." in s: s=s.replace(".","").replace(",", ".")
    elif "," in s: s=s.replace(",", ".")
    return float(s)
def read_journal(path):
    wb=load_workbook(path,read_only=True,data_only=True)
    sheets={}; journal=None
    for ws in wb.worksheets:
        sheets[ws.title]={"rows":ws.max_row,"columns":ws.max_column}
        first=next(ws.iter_rows(min_row=1,max_row=1,values_only=True),())
        if "journal" in norm(ws.title) or any(norm(x) in {"hesapno","accountno"} for x in first): journal=ws
    if journal is None:
        wb.close(); raise ValueError("No journal-like source table found")
    rows=list(journal.iter_rows(values_only=True)); title=journal.title; wb.close()
    headers=[str(x).strip() if x is not None else "" for x in rows[1]]
    return title,headers,rows[2:],sheets
def map_columns(headers):
    normalized=[norm(h) for h in headers]
    aliases={"account_code":("hesapno","hesapkodu","accountcode"),"account_name":("hesapaciklamasi","hesapadi","accountname"),"description":("belgeaciklamasi","aciklama","description"),"voucher_no":("yevmno","fisnumarasi","voucherno"),"document_type_no":("belgetipno","belgetipinumara"),"date":("yevmiyetarihi","fistarihi","date"),"debit":("borc","debit"),"credit":("alacak","credit"),"balance":("bakiye","balance","hareketbakiyesi","borcbakiye","alacakbakiye"),"record_no":("kayitno","recordno"),"voucher_type":("fisturu","vouchertype"),"invoice_no":("faturano","invoiceno"),"voucher_class":("fistipi","vouchertypeclass")}
    result={}
    for key,names in aliases.items():
        candidates=[i for i,h in enumerate(normalized) if h in {norm(n) for n in names}]
        result[key]=candidates[0] if candidates else None
    return result
def require_balance(path,workbook_sheets,headers,mapping):
    searched=[f"{path.name}: sheet {name}, dimensions {meta['rows']}x{meta['columns']}" for name,meta in workbook_sheets.items()]
    searched.append(f"journal headers: {headers!r}")
    if mapping.get("balance") is None: raise BalanceSourceUnresolved(searched)
