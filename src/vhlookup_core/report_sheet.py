from __future__ import annotations

import re
from collections.abc import Iterable
from datetime import date, datetime, timedelta
from math import isfinite, isnan

import pandas as pd
from openpyxl import LXML, Workbook, __version__ as openpyxl_version
from openpyxl.cell import Cell, WriteOnlyCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pandas.api.types import is_bool, is_float, is_integer, is_scalar


WIDTH_SCAN_ROW_LIMIT = 200
FAST_SHEET_MIN_CELLS = 10_000
_SPECIAL_TEXT = re.compile(r"[&<>\x00-\x1f\ud800-\udfff\ufffe\uffff]")
_FAST_WRITER = LXML and openpyxl_version.startswith("3.1.")


def _plain_row(number: int, letters: tuple[str, ...], values: tuple) -> str | None:
    """Encode only simple, unformatted values. Delegate all other rows to openpyxl."""
    parts = [f'<row r="{number}">']
    for letter, value in zip(letters, values):
        if type(value) is str:
            if not value:
                parts.append(f'<c r="{letter}{number}" t="inlineStr"></c>')
            elif len(value) > 32767 or value[0] in "=#" or value != value.strip() or _SPECIAL_TEXT.search(value):
                return None
            else:
                parts.append(f'<c r="{letter}{number}" t="inlineStr"><is><t>{value}</t></is></c>')
        elif value is None or value is pd.NA or (type(value) is float and isnan(value)):
            parts.append(f'<c r="{letter}{number}" t="inlineStr"></c>')
        elif type(value) is int or (type(value) is float and isfinite(value)):
            parts.append(f'<c r="{letter}{number}" t="n"><v>{value:.16g}</v></c>')
        else:
            return None
    parts.append("</row>")
    return "".join(parts)


def _excel_value(value: object) -> object:
    """Match the scalar conversions of DataFrame.to_excel(index=False)."""
    if type(value) in (str, int, bool):
        return value
    if is_float(value):
        if isfinite(value):
            return float(value)
        return "" if isnan(value) else str(value)
    if is_scalar(value) and pd.isna(value):
        return ""
    if is_integer(value):
        return int(value)
    if is_bool(value):
        return bool(value)
    if getattr(value, "tzinfo", None) is not None:
        raise ValueError("Excel does not support datetimes with timezones.")
    if isinstance(value, (date, timedelta)):
        return value
    return str(value)


class ReportSheet:
    """Stream a data frame, retaining only cells that need annotations.

    Row and column numbers use Excel coordinates, including the header row.
    """

    def __init__(self, book: Workbook, name: str, frame: pd.DataFrame) -> None:
        if len(frame) + 1 > 1_048_576 or len(frame.columns) > 16_384:
            raise ValueError(f"엑셀 시트 크기 제한을 초과했습니다: {name} ({len(frame)}행, {len(frame.columns)}열)")
        self.sheet = book.create_sheet(name)
        self.frame = frame
        self.column_positions: dict[str, int] = {}
        for index, column in enumerate(frame.columns, 1):
            self.column_positions.setdefault(str(column), index)
        self._annotations: dict[int, dict[int, Cell]] = {}

    def annotated_cell(self, row: int, column: int) -> Cell:
        cells = self._annotations.setdefault(row, {})
        if column not in cells:
            cells[column] = WriteOnlyCell(self.sheet)
        return cells[column]

    def write(self, max_width: int) -> None:
        self.sheet.freeze_panes = "A2"
        if self.frame.columns.empty:
            return
        # A write-only sheet normally lacks dimensions. Providing the known
        # range lets read-only clients preview it without scanning every row.
        last_column = get_column_letter(len(self.frame.columns))
        dimension = f"A1:{last_column}{len(self.frame) + 1}"
        self.sheet.calculate_dimension = lambda: dimension
        if len(self.frame):
            self.sheet.auto_filter.ref = dimension

        header_fill = PatternFill("solid", fgColor="1F6F5F")
        header_font = Font(color="FFFFFF", bold=True)
        alignment = Alignment(horizontal="center", vertical="center")
        side = Side(style="thin")
        border = Border(left=side, right=side, top=side, bottom=side)
        sample = self.frame.head(WIDTH_SCAN_ROW_LIMIT)
        for column, (name, values) in enumerate(sample.items(), 1):
            width = max(len(str(name)), max((len(str(_excel_value(v))) for v in values), default=0))
            self.sheet.column_dimensions[get_column_letter(column)].width = max(10, min(width + 2, max_width))
            cell = self.annotated_cell(1, column)
            if cell.fill.fill_type is None:
                cell.fill = header_fill
            cell.font = header_font
            cell.alignment = alignment
            cell.border = border

        if _FAST_WRITER and self.frame.size >= FAST_SHEET_MIN_CELLS:
            _write_fast(self)
            return
        self.sheet.append(self._cells(1, self.frame.columns))
        for row, values in enumerate(self.frame.itertuples(index=False, name=None), 2):
            self.sheet.append(self._cells(row, values))
        self.sheet.close()

    def _cells(self, row: int, values: Iterable[object]) -> list:
        cells = self._annotations.pop(row, {})
        output = []
        for column, raw in enumerate(values, 1):
            value = _excel_value(raw)
            if column not in cells and not isinstance(value, (date, timedelta)):
                output.append(value)
                continue
            cell = cells.get(column) or WriteOnlyCell(self.sheet)
            if isinstance(value, timedelta):
                cell.value = value.total_seconds() / 86400
                cell.number_format = "0"
            else:
                cell.value = value
                if isinstance(value, date):
                    cell.number_format = "YYYY-MM-DD HH:MM:SS" if isinstance(value, datetime) else "YYYY-MM-DD"
            output.append(cell)
        return output


# Only the openpyxl 3.1 adapter uses private streaming hooks. Other
# versions and installations without lxml go through Worksheet.append.
if _FAST_WRITER:
    from lxml import etree
    from openpyxl.worksheet._writer import WorksheetWriter

    class _FrameWriter(WorksheetWriter):
        report: ReportSheet

        def write_rows(self) -> None:
            report = self.report
            # The write-only sheet calls write_rows on close. Its writer still
            # owns the surrounding XML, styles, comments and relationships.
            xf = self.xf.send(True)
            try:
                with xf.element("sheetData"):
                    header = report._cells(1, report.frame.columns)
                    self.write_row(xf, self.ws._values_to_row(header, 1), 1)
                    letters = tuple(get_column_letter(i) for i in range(1, len(header) + 1))
                    rows = report.frame.itertuples(index=False, name=None)
                    for number, values in enumerate(rows, 2):
                        xml = None if number in report._annotations else _plain_row(number, letters, values)
                        if xml is not None:
                            xf.write(etree.fromstring(xml))
                        else:
                            cells = report._cells(number, values)
                            self.write_row(xf, self.ws._values_to_row(cells, number), number)
            finally:
                self.xf.send(None)


def _write_fast(report: ReportSheet) -> None:
    sheet = report.sheet
    writer = sheet._writer = _FrameWriter(sheet)
    writer.report = report
    try:
        writer.write_top()
        sheet.close()
    except Exception:
        writer.close()
        writer.cleanup()
        raise
    finally:
        # The workbook keeps its writer until save. Release the frame now.
        del writer.report
