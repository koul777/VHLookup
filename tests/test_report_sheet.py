from datetime import date, datetime, timedelta
from io import BytesIO

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill
from openpyxl.utils.exceptions import IllegalCharacterError

from vhlookup_core import report_sheet


def _snapshot(frame):
    book = Workbook(write_only=True)
    report = report_sheet.ReportSheet(book, "결과", frame)
    cell = report.annotated_cell(4, 2)
    cell.comment = Comment("확인 필요", "VHLookup")
    cell.fill = PatternFill("solid", fgColor="FFFF00")
    report.write(max_width=44)
    output = BytesIO()
    book.save(output)
    saved = load_workbook(output)
    try:
        sheet = saved["결과"]
        return (
            sheet.freeze_panes,
            sheet.auto_filter.ref,
            [c.width for c in sheet.column_dimensions.values()],
            [[(c.value, c.data_type, c.number_format, c.fill.fgColor.rgb, c.comment and c.comment.text)
              for c in row] for row in sheet.rows],
        )
    finally:
        saved.close()


@pytest.mark.skipif(not report_sheet._FAST_WRITER, reason="Requires openpyxl 3.1 and lxml")
def test_fast_rows_match_standard_writer_for_mixed_values_and_annotations(monkeypatch):
    frame = pd.DataFrame([
        ["001", "부서 📁", 1.2345678901234567, -5],
        ["", None, float("nan"), pd.NA],
        ["002", "표시", 0, -0.0],
        ["=A2", "#N/A", "<ab> & c", "  "],
        ["공백 ", "줄\n바꿈", True, False],
        [date(2026, 2, 3), datetime(2026, 1, 4, 12), timedelta(hours=3), pd.NaT],
        [float("inf"), float("-inf"), '"문자"', "a" * 32768],
        ["마지막", 1234567890123456, 1.5e-10, "끝"],
    ], columns=["코드", "이름", "값", "기타"], dtype=object)
    monkeypatch.setattr(report_sheet, "FAST_SHEET_MIN_CELLS", 1)
    original = report_sheet._plain_row
    fast_rows = []

    def encode(number, letters, values):
        xml = original(number, letters, values)
        if xml is not None:
            fast_rows.append(number)
        return xml

    monkeypatch.setattr(report_sheet, "_plain_row", encode)
    actual = _snapshot(frame)
    assert fast_rows == [2, 3, 9]
    assert actual[:2] == ("A2", "A1:D9")
    assert actual[-1][3][1][-1] == "확인 필요"
    monkeypatch.setattr(report_sheet, "_FAST_WRITER", False)
    assert actual == _snapshot(frame)


def test_report_rejects_illegal_excel_text(monkeypatch):
    monkeypatch.setattr(report_sheet, "FAST_SHEET_MIN_CELLS", 1)
    book = Workbook(write_only=True)
    report = report_sheet.ReportSheet(book, "결과", pd.DataFrame({"코드": ["A\x00B"]}))
    with pytest.raises(IllegalCharacterError):
        report.write(max_width=44)
