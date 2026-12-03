import unittest
from src.counter_account import counter_accounts_for_row
from src.muavin_validator import normalize_counter
from src.muavin_engine import running_balances
class CounterTests(unittest.TestCase):
 def test_pair(self):
  a={"voucher_no":"1","kebir":"100","debit":1,"credit":0}; b={"voucher_no":"1","kebir":"120","debit":0,"credit":1}
  self.assertEqual(counter_accounts_for_row(a,[a,b]),"120"); self.assertEqual(counter_accounts_for_row(b,[a,b]),"100")
 def test_multiple(self):
  rows=[{"voucher_no":"2","kebir":"120","debit":10,"credit":0},{"voucher_no":"2","kebir":"100","debit":0,"credit":2},{"voucher_no":"2","kebir":"391","debit":0,"credit":3},{"voucher_no":"2","kebir":"600","debit":0,"credit":5},{"voucher_no":"2","kebir":"600","debit":0,"credit":1}]
  self.assertEqual(counter_accounts_for_row(rows[0],rows),"100,391,600")
 def test_many_debits_one_credit(self):
  rows=[{"voucher_no":"3","kebir":"100","debit":4,"credit":0},{"voucher_no":"3","kebir":"361","debit":5,"credit":0},{"voucher_no":"3","kebir":"102","debit":0,"credit":9}]
  self.assertEqual(counter_accounts_for_row(rows[2],rows),"100,361")
 def test_duplicate_once(self):
  rows=[{"voucher_no":"4","kebir":"120","debit":8,"credit":0},{"voucher_no":"4","kebir":"600","debit":0,"credit":3},{"voucher_no":"4","kebir":"600","debit":0,"credit":5}]
  self.assertEqual(counter_accounts_for_row(rows[0],rows),"600")
 def test_counter_is_text(self):
  row={"voucher_no":"5","kebir":"120","debit":1,"credit":0}; other={"voucher_no":"5","kebir":"391","debit":0,"credit":1}
  result=counter_accounts_for_row(row,[row,other]); self.assertIsInstance(result,str); self.assertEqual(result,"391")
 def test_excel_numeric_counter_normalization(self):
  self.assertEqual(normalize_counter(391.6),"391,600"); self.assertEqual(normalize_counter(100.361),"100,361")
 def test_running_balance_within_adjacent_code(self):
  rows=[{"account_code":"102.01.1001","debit":0,"credit":260},{"account_code":"102.01.1001","debit":165000,"credit":0}]
  result=running_balances(rows)
  self.assertEqual([r["amount"] for r in result],[-260,165000]); self.assertEqual([r["balance"] for r in result],[-260,164740])
 def test_running_balance_resets_when_code_changes(self):
  rows=[{"account_code":"100.00.0001","debit":0,"credit":5022.6},{"account_code":"100.00.0001","debit":0,"credit":740},{"account_code":"100.00.0001","debit":6500,"credit":0},{"account_code":"102.01.1001","debit":8,"credit":0},{"account_code":"100.00.0001","debit":3,"credit":0}]
  result=running_balances(rows)
  self.assertEqual([round(r["balance"],2) for r in result],[-5022.6,-5762.6,737.4,8,3])
if __name__=="__main__": unittest.main()
