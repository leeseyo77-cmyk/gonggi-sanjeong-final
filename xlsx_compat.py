"""openpyxl이 못 여는 엑셀 우회 — import만 하면 적용된다.

엑셀의 '인쇄 제목'(_xlnm.Print_Titles) 이름이 '#N/A'처럼 깨져 있으면 openpyxl 3.1은
"#N/A is not a valid print titles definition"으로 통합 문서 전체를 열지 못한다
(내역서 원본에서 인쇄 제목 행을 지웠거나 시트를 옮기며 깨진 경우 흔하다).
인쇄 영역(Print_Area)은 openpyxl이 이미 경고만 내고 넘어가므로, 인쇄 제목도 같은 식으로
깨진 값이면 '인쇄 제목 없음'으로 읽는다. 내역 값에는 영향이 없다.
"""
import warnings

import openpyxl.reader.workbook as _wb_reader
from openpyxl.worksheet.print_settings import PrintTitles as _PrintTitles


class _LenientPrintTitles(_PrintTitles):
    @classmethod
    def from_string(cls, value):
        try:
            return _PrintTitles.from_string(value)
        except (ValueError, TypeError):
            warnings.warn(f"인쇄 제목 이름이 깨져 있어 무시합니다: {value}")
            return _PrintTitles()


if _wb_reader.PrintTitles is _PrintTitles:
    _wb_reader.PrintTitles = _LenientPrintTitles
