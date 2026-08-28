import csv
import io
import unittest
from unittest.mock import patch

from openpyxl import Workbook

from services.transaction_file_service import CSV_HEADERS, convert_to_csv, parse_pdf


class _FakePage:
    def extract_text(self, extraction_mode=None):
        return """거래일자      구분      거래금액      거래 후 잔액      거래내용
2026-08-27 14:54:26    체크카드결제       -1,860       276,558    토스페이_TOSS
2026-08-26 20:35:52    체크카드결제       -9,900       585,002    커몬뮤직플렉스코인노래연
                                                  습장
"""


class TransactionFileServiceTest(unittest.TestCase):
    @patch("pypdf.PdfReader")
    def test_toss_pdf_rows_and_wrapped_description_are_parsed(self, reader):
        reader.return_value.pages = [_FakePage()]
        rows = parse_pdf(b"fake pdf")
        self.assertEqual(rows[0], {
            "거래일자": "2026-08-27 14:54:26",
            "구분": "체크카드결제",
            "거래금액": -1860,
            "거래후잔액": 276558,
            "거래내용": "토스페이_TOSS",
        })
        self.assertEqual(rows[1]["거래내용"], "커몬뮤직플렉스코인노래연 습장")


    def test_xlsx_is_converted_to_utf8_bom_csv(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["거래일자", "구분", "거래금액", "거래 후 잔액", "거래내용"])
        sheet.append(["2026-08-27 14:54:26", "체크카드결제", "-1,860", "276,558", "토스페이_TOSS"])
        source = io.BytesIO()
        workbook.save(source)

        result, count = convert_to_csv("거래내역.xlsx", source.getvalue())
        self.assertTrue(result.startswith(b"\xef\xbb\xbf"))
        self.assertEqual(count, 1)
        rows = list(csv.DictReader(io.StringIO(result.decode("utf-8-sig"))))
        self.assertEqual(tuple(rows[0]), CSV_HEADERS)
        self.assertEqual(rows[0]["거래금액"], "-1860")


if __name__ == "__main__":
    unittest.main()
