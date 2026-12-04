"""Account codes typed in the UI: one code, several codes, odd separators, typos."""
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from application.service import run_reconciliation
from domain.models import Status
from domain.normalization import parse_account_codes
from domain.period import AccountingPeriod

PERIOD = AccountingPeriod(2026, 9)


def prior(path):
    wb = Workbook(); ws = wb.active; ws.title = "26.08"
    ws.append(["미지급금 명세"]); ws.append(["코드", "거래처", "날짜", "적요", "금액"])
    ws.append([None, None, "2026-08-01", "8월 물류비", 1000000])
    ws.append(["001111", "가상물류", "소계", None, "=SUM(E3:E3)"])
    ws.append([None, None, "2026-08-02", "8월 포장재", 500000])
    ws.append(["002222", "한빛포장", "소계", None, "=SUM(E5:E5)"])
    ws.append(["합 계", None, None, None, '=SUMIF(C3:C6,"소계",E3:E6)'])
    wb.save(path); wb.close()


def raw(path):
    """Two vendors paid under two different payable accounts, plus an unrelated cash line."""
    wb = Workbook(); ws = wb.active
    ws.append(["기표일자", "계정코드", "계정과목명", "거래처코드", "거래처명", "적요", "차변", "대변"])
    ws.append(["2026-09-05", "25301", "미지급금", "001111", "가상물류", "8월 물류비 지급", 1000000, 0])
    ws.append(["2026-09-06", "25302", "외주미지급금", "002222", "한빛포장", "8월 포장재 지급", 500000, 0])
    ws.append(["2026-09-07", "11100", "현금", "009999", "무관", "관계없음", 777, 0])
    wb.save(path); wb.close()


class ParseTests(unittest.TestCase):
    def test_separators(self):
        for text in ("25301,25302", "25301, 25302", "25301，25302", "25301 25302",
                     "25301;25302", "25301\n25302", " 25301 ,, 25302 , "):
            with self.subTest(text=text):
                self.assertEqual(parse_account_codes(text), {"25301", "25302"})

    def test_single_empty_and_none(self):
        self.assertEqual(parse_account_codes("25301"), {"25301"})
        self.assertEqual(parse_account_codes("  ,  "), set())
        self.assertEqual(parse_account_codes(None), set())

    def test_leading_zeros_are_kept(self):
        self.assertEqual(parse_account_codes("0253"), {"0253"})


class SampleRunTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(); self.addCleanup(self.tmp.cleanup)
        d = Path(self.tmp.name)
        self.p = d / "p.xlsx"; self.r = d / "r.xlsx"
        prior(self.p); raw(self.r)

    def run_codes(self, text):
        return run_reconciliation([self.p], [self.r], parse_account_codes(text), PERIOD)

    def matched(self, run):
        return sorted(x.prior.vendor_code for x in run.results if x.status == Status.MATCHED)

    def test_each_single_code_only_reconciles_its_own_account(self):
        self.assertEqual(self.matched(self.run_codes("25301")), ["001111"])
        self.assertEqual(self.matched(self.run_codes("25302")), ["002222"])

    def test_two_codes_reconcile_both_accounts(self):
        for text in ("25301,25302", "25301, 25302", "25301，25302", "25301 25302"):
            with self.subTest(text=text):
                run = self.run_codes(text)
                self.assertEqual(self.matched(run), ["001111", "002222"])
                self.assertEqual(run.unseen_account_codes, [])

    def test_typo_in_one_of_two_codes_is_reported_not_silent(self):
        run = self.run_codes("25301,25399")
        self.assertEqual(self.matched(run), ["001111"])
        self.assertEqual(run.unseen_account_codes, ["25399"])

    def test_unrelated_cash_account_is_never_used(self):
        run = self.run_codes("11100")
        self.assertEqual(self.matched(run), [])

    def test_no_matching_code_names_the_codes_in_the_error(self):
        with self.assertRaises(ValueError) as ctx:
            self.run_codes("25399")
        self.assertIn("25399", str(ctx.exception))


def trade_prior(path, amount_header):
    """A 외상매입금 statement whose amount column is titled with the account name."""
    wb = Workbook(); ws = wb.active; ws.title = "26.08"
    ws.append(["외상매입금 명세"]); ws.append(["코드", "거래처", "날짜", "적요", amount_header])
    ws.append([None, None, "2026-08-01", "8월 원재료", 1000000])
    ws.append(["001111", "가상상사", "소계", None, "=SUM(E3:E3)"])
    ws.append(["합 계", None, None, None, '=SUMIF(C3:C4,"소계",E3:E4)'])
    wb.save(path); wb.close()


def trade_raw(path):
    wb = Workbook(); ws = wb.active
    ws.append(["기표일자", "계정코드", "계정과목명", "거래처코드", "거래처명", "적요", "차변", "대변"])
    ws.append(["2026-09-05", "25100", "외상매입금", "001111", "가상상사", "8월 원재료", 1000000, 0])
    ws.append(["2026-09-20", "25100", "외상매입금", "001111", "가상상사", "9월 원재료", 0, 300000])
    wb.save(path); wb.close()


class OtherAccountTests(unittest.TestCase):
    """Accounts other than 25301: the same flow end to end, including the month-end statement."""

    def test_trade_payables_with_the_account_name_as_amount_header(self):
        from adapters.excel.month_end_statement import write_month_end_statement
        from adapters.excel.reader import classify_excel_input
        from openpyxl import load_workbook
        for header in ("금액", "외상매입금", "미지급비용", "금액(원)"):
            with self.subTest(header=header), tempfile.TemporaryDirectory() as folder:
                p, r, out = Path(folder) / "p.xlsx", Path(folder) / "r.xlsx", Path(folder) / "out.xlsx"
                trade_prior(p, header); trade_raw(r)
                self.assertEqual(classify_excel_input(p), "prior")
                run = run_reconciliation([p], [r], parse_account_codes("25100"), PERIOD)
                self.assertEqual([x.status for x in run.results], [Status.MATCHED])
                write_month_end_statement(out, [p], run.results, run.new_items, run.issues, PERIOD,
                                          journal_items=run.journal_items, journal_sources=run.journal_sources)
                wb = load_workbook(out)
                try:
                    body = [row[3] for row in wb["26.09 당월명세서"].iter_rows(min_row=3, values_only=True)]
                    self.assertIn("9월 원재료", body)
                finally:
                    wb.close()


class HeaderVariantTests(unittest.TestCase):
    def test_common_statement_header_names_are_recognised(self):
        from adapters.excel.reader import classify_excel_input
        base = ["거래처코드", "거래처명", "날짜", "적요", "금액"]
        for index, name in ((0, "거래처번호"), (0, "업체코드"), (1, "상호"), (1, "업체"),
                            (3, "품명"), (3, "거래내용"), (4, "외상매입금"), (4, "미지급비용")):
            with self.subTest(name=name), tempfile.TemporaryDirectory() as folder:
                header = list(base); header[index] = name
                wb = Workbook(); ws = wb.active; ws.title = "26.08"
                ws.append(header); ws.append(["001", "가상", "2026-08-01", "x", 100])
                path = Path(folder) / "p.xlsx"; wb.save(path); wb.close()
                self.assertEqual(classify_excel_input(path), "prior")

    def test_a_ledger_without_account_code_column_is_not_taken_for_a_statement(self):
        from adapters.excel.reader import classify_excel_input, explain_unrecognized
        with tempfile.TemporaryDirectory() as folder:
            wb = Workbook(); ws = wb.active
            ws.append(["일자", "거래처코드", "거래처명", "적요", "차변", "대변", "잔액"])
            ws.append(["2026-09-01", "001", "가상", "x", 100, 0, 0])
            path = Path(folder) / "ledger.xlsx"; wb.save(path); wb.close()
            self.assertEqual(classify_excel_input(path), "unknown")
            self.assertIn("계정코드 열이 없음", explain_unrecognized(path))


if __name__ == "__main__":
    unittest.main()
