"""깨진 인쇄 제목 이름(#N/A)이 있는 엑셀도 열리는지 — xlsx_compat (샘플 불필요)."""
import io
import re
import subprocess
import sys
import unittest
import zipfile

import openpyxl

from _support import REPO


def _broken_xlsx() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "내역서"
    ws["A1"] = "공 종 명"
    ws["A2"] = "터파기"
    ws.print_title_rows = "1:1"
    buf = io.BytesIO()
    wb.save(buf)
    src = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == "xl/workbook.xml":
                data, n = re.subn(rb"(_xlnm\.Print_Titles\"[^>]*>)[^<]*<", rb"\1#N/A<", data)
                assert n == 1, data
            z.writestr(info, data)
    return out.getvalue()


class BrokenPrintTitlesTest(unittest.TestCase):
    def test_plain_openpyxl_fails(self):
        # 우회 없이 열면 실패해야 테스트가 의미 있다(새 프로세스에서 확인)
        code = ("import io,sys,openpyxl;"
                "openpyxl.load_workbook(io.BytesIO(sys.stdin.buffer.read()), data_only=True)")
        r = subprocess.run([sys.executable, "-c", code], input=_broken_xlsx(), capture_output=True)
        self.assertNotEqual(r.returncode, 0)
        self.assertIn(b"print titles", r.stderr)

    def test_opens_with_compat(self):
        import xlsx_compat  # noqa: F401
        data = _broken_xlsx()
        for kw in ({"data_only": True, "keep_links": False}, {"read_only": True, "data_only": True}):
            wb = openpyxl.load_workbook(io.BytesIO(data), **kw)
            self.assertEqual(wb["내역서"]["A2"].value, "터파기")

    def test_valid_print_titles_kept(self):
        import xlsx_compat  # noqa: F401
        wb = openpyxl.Workbook()
        wb.active.print_title_rows = "1:2"
        buf = io.BytesIO()
        wb.save(buf)
        wb2 = openpyxl.load_workbook(io.BytesIO(buf.getvalue()))
        self.assertEqual(wb2.active.print_title_rows, "$1:$2")


if __name__ == "__main__":
    unittest.main()
