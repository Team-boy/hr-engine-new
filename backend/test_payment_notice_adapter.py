import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
import xlwt

sys.path.insert(0, str(Path(__file__).parent))

from core.payment_notice_adapter import read_payment_notice_excel


SALARY_DETAIL_SHEET = "\u5de5\u8d44\u660e\u7ec6"
SEQ = "\u5e8f\u53f7"
EMPLOYEE_NAME = "\u5458\u5de5\u59d3\u540d\uff08\u5fc5\u586b\uff09"
ID_CARD = "\u8eab\u4efd\u8bc1\u53f7\u7801\uff08\u5fc5\u586b\uff09"
BANK_CARD = "\u94f6\u884c\u5361\u5361\u53f7"
BANK_NAME = "\u5f00\u6237\u884c"
PHONE = "\u624b\u673a"
EMPLOYEE_NO = "\u5de5\u53f7"
PRETAX_SALARY = "\u7a0e\u524d\u5de5\u8d44"
PAYABLE_SALARY = "\u5e94\u53d1\u5de5\u8d44"
TAXABLE_SALARY = "\u5e94\u7a0e\u5de5\u8d44"
TAX = "\u4e2a\u7a0e"
REAL_PAY = "\u5b9e\u53d1\u5de5\u8d44"


class PaymentNoticeAdapterTests(unittest.TestCase):
    def _read_rows(self, rows):
        wb = Workbook()
        ws = wb.active
        ws.title = SALARY_DETAIL_SHEET
        for row in rows:
            ws.append(row)

        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
            path = Path(tmp.name)
        try:
            wb.save(path)
            return read_payment_notice_excel(str(path))
        finally:
            path.unlink(missing_ok=True)

    def _read_xls_rows(self, rows):
        wb = xlwt.Workbook()
        ws = wb.add_sheet(SALARY_DETAIL_SHEET)
        for row_idx, row in enumerate(rows):
            for col_idx, value in enumerate(row):
                ws.write(row_idx, col_idx, value)

        with tempfile.NamedTemporaryFile(suffix=".xls", delete=False) as tmp:
            path = Path(tmp.name)
        try:
            wb.save(str(path))
            return read_payment_notice_excel(str(path))
        finally:
            path.unlink(missing_ok=True)

    def test_salary_detail_header_can_be_on_second_row(self):
        data = self._read_rows([
            ["", "", "", "", "", "", "", "", "", "", "", "", "", "AE", "AF", "", "", "", "", "", "W", "AG"],
            ["\u6240\u5c5e\u90e8\u95e8", EMPLOYEE_NO, EMPLOYEE_NAME, ID_CARD, BANK_CARD, BANK_NAME, PHONE,
             "\u793e\u4fdd\u6240\u5c5e\u5730", "\u5165\u804c\u65f6\u95f4", "\u8f6c\u6b63\u65e5\u671f",
             "\u79bb\u804c\u65f6\u95f4", "\u5f53\u6708\u5de5\u4f5c\u5929\u6570", "\u57fa\u672c\u85aa\u8d44",
             "\u672c\u6708\u5e94\u53d1\u5408\u540c\u85aa\u8d44", "\u5176\u4ed6\u6263\u6b3e", PRETAX_SALARY,
             "\u517b\u8001\u4e2a\u4eba", "\u533b\u7597\u4e2a\u4eba", "\u5931\u4e1a\u4e2a\u4eba",
             "\u516c\u79ef\u91d1\u4e2a\u4eba", "\u793e\u4fdd\u516c\u79ef\u91d1\u4e2a\u4eba\u5408\u8ba1",
             TAXABLE_SALARY, TAX, REAL_PAY, "\u5907\u6ce8"],
            ["", EMPLOYEE_NO, "", "", "", "", "", "", "", "", "", "", "", "", "", "",
             "\u517b\u8001\u4e2a\u4eba", "\u533b\u7597\u4e2a\u4eba", "\u5931\u4e1a\u4e2a\u4eba", "", "", "", "", "", ""],
            ["", "1", "Yang Yanhong", "320121199301273727", "6226220226401965", "bank", "18652001715",
             "", "", "", "", "", "", 7000, 17, 6983, 390.4, 107.6, 24.4, 199, 721.4, 6261.6, 37.85, 6223.75, ""],
            ["", "2", "Liu Huipeng", "430921199404197420", "6222034000023471174", "bank", "18973750964",
             "", "", "", "", "", "", 4290, "", 4290, 281.84, 32.38, 7.08, 118, 439.3, 3850.7, 0, 3850.7, ""],
            ["", "", "", "", "", "", "", "", "", "", "", "", 0, 11290, 17, 11273, 672.24, 139.98, 31.48,
             317, 1160.7, 10112.3, 37.85, 10074.45, ""],
            ["", "1.\u6807\u9ec4\u90e8\u5206\u4e3a\u5fc5\u586b\u9879"],
        ])

        self.assertEqual([s["name"] for s in data["salaries"]], ["Yang Yanhong", "Liu Huipeng"])
        self.assertEqual(data["salaries"][0]["taxable"], 6261.6)
        self.assertEqual(data["salaries"][1]["pretax"], 4290)

    def test_salary_detail_header_on_first_row_still_uses_named_columns(self):
        data = self._read_rows([
            [SEQ, EMPLOYEE_NAME, ID_CARD, BANK_CARD, BANK_NAME, PHONE, PAYABLE_SALARY, TAXABLE_SALARY, TAX, REAL_PAY],
            [1, "Zhang San", "110101199001010010", "6222000000000000", "bank", "13800000000", 8000, 6500, 45, 6455],
        ])

        self.assertEqual(data["salaries"], [{"seq": 1, "name": "Zhang San", "pretax": 8000.0, "taxable": 6500.0}])

    def test_salary_detail_supports_legacy_xls_files(self):
        data = self._read_xls_rows([
            [SEQ, EMPLOYEE_NAME, ID_CARD, BANK_CARD, BANK_NAME, PHONE, PAYABLE_SALARY, TAXABLE_SALARY, TAX, REAL_PAY],
            [1, "Xls User", "110101199001010010", "6222000000000000", "bank", "13800000000", 8000, 6500, 45, 6455],
        ])

        self.assertEqual(data["salaries"], [{"seq": 1, "name": "Xls User", "pretax": 8000.0, "taxable": 6500.0}])


if __name__ == "__main__":
    unittest.main()
