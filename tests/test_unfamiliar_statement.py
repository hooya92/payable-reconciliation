"""A statement whose header is only partly familiar still produces the month-end file, with the
reason written beside the table; non-liability account codes are warned about."""
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from adapters.excel.companion_sheets import review_data_rows
from domain.normalization import non_liability_codes
from tests.test_webui_session import FakeDialogs, wait
from webui.session import Session


def unfamiliar_prior(path):
    wb = Workbook(); ws = wb.active; ws.title = "26.08"
    ws.append(["미지급금 명세서"]); ws.append(["거래처코드", "거래처명", "날짜", "적요", "지급액"])
    ws.append([None, None, "2026-08-31", "8월 물류비", 1000000])
    ws.append(["001111", "가상물류", "소계", None, "=SUM(E3:E3)"])
    ws.append(["합 계", None, None, None, '=SUMIF(C3:C4,"소계",E3:E4)'])
    wb.save(path); wb.close()


def raw(path, code="25301"):
    wb = Workbook(); ws = wb.active
    ws.append(["기표일자", "계정코드", "계정과목명", "거래처코드", "거래처명", "적요", "차변", "대변"])
    ws.append(["2026-09-05", code, "미지급금", "001111", "가상물류", "8월 물류비", 1000000, 0])
    wb.save(path); wb.close()


class UnfamiliarStatementTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(); self.addCleanup(self.tmp.cleanup)
        d = Path(self.tmp.name)
        self.p, self.r, self.out = d / "p.xlsx", d / "r.xlsx", d / "out.xlsx"
        unfamiliar_prior(self.p); raw(self.r)
        self.dialogs = FakeDialogs(); self.dialogs.save_to = str(self.out)
        self.s = Session(self.dialogs)

    def test_it_is_accepted_run_reports_the_reason_and_the_file_is_still_made(self):
        self.s.add_paths("prior", [self.p]); wait(self.s)
        st = self.s.state()
        self.assertEqual(st["files"]["prior"], ["p.xlsx"])
        self.assertIn("금액 열이 없음", st["notices"][0]["message"])
        self.s.add_paths("douzone", [self.r]); wait(self.s)
        self.s.run_reconciliation(); wait(self.s, "running")
        st = self.s.state()
        self.assertEqual(st["banner"]["title"], "명세서 양식 확인 필요")
        self.assertTrue(st["can_export"])
        self.s.export_month_end()
        wb = load_workbook(self.out)
        try:
            ws = wb.worksheets[0]
            self.assertEqual(ws.title, "26.09 당월명세서")
            self.assertEqual(ws["F2"].value, "처리상태")
            self.assertEqual(ws["F3"].value, "⚠ 자동 대사 안 됨 · 머리글에 금액 열이 없음")
            self.assertEqual([ws.cell(3, c).value for c in range(1, 6)], [None, None, "2026-08-31", "8월 물류비", 1000000])
            self.assertEqual(ws["E4"].value, "=SUM(E3:E3)")
            rows = list(wb["검토필요"].iter_rows(min_row=5, values_only=True))
            self.assertEqual(rows[0][0], "입력 데이터 확인")
            self.assertEqual(rows[1][:2], ("원장 미반영", "001111"))
            self.assertGreater(review_data_rows(wb["검토필요"]), 0)   # next month stays blocked until fixed
        finally:
            wb.close()

    def test_a_file_with_no_table_is_still_refused(self):
        junk = Path(self.tmp.name) / "junk.xlsx"; wb = Workbook(); wb.active.append(["메모"]); wb.save(junk)
        self.s.add_paths("prior", [junk]); wait(self.s)
        self.assertEqual(self.s.state()["files"]["prior"], [])


class AccountKindTests(unittest.TestCase):
    def test_non_liability_codes(self):
        self.assertEqual(non_liability_codes({"25301", "13100", "10800", "253"}), ["10800", "13100"])

    def test_an_asset_code_runs_with_a_warning(self):
        with tempfile.TemporaryDirectory() as folder:
            from tests.test_account_codes import prior
            p, r = Path(folder) / "p.xlsx", Path(folder) / "r.xlsx"
            prior(p); raw(r, "13100")
            s = Session(FakeDialogs()); s.set_account_codes("13100")
            s.add_paths("prior", [p]); wait(s); s.add_paths("douzone", [r]); wait(s)
            s.state()
            s.run_reconciliation(); wait(s, "running")
            st = s.state()
            self.assertIn("부채 계정이 아닌 코드(13100)", st["banner"]["detail"])
            self.assertTrue(any(n["title"] == "부채 계정이 아닌 계정코드" for n in st["notices"]))


if __name__ == "__main__":
    unittest.main()
