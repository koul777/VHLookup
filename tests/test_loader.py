from datetime import datetime
from zipfile import ZipFile

import pandas as pd
from openpyxl import Workbook
import pytest

from vhlookup_core.loader import ExcelLoader, PreviewLoader
from vhlookup_core.sheet import SheetDetector


def test_excel_load_preserves_typed_cells_and_sheets_with_or_without_dimensions(tmp_path):
    for write_only in (False, True):
        path = tmp_path / f"data-{write_only}.xlsx"
        book = Workbook(write_only=write_only)
        sheet = book.create_sheet() if write_only else book.active
        sheet.title = "기록"
        sheet.append(["사번", "금액", "승인", "일자"])
        sheet.append(["001", 23.5, True, datetime(2026, 1, 2, 15, 30)])
        sheet.append(["002", None, False, datetime(2026, 1, 3)])
        book.create_sheet("빈시트")
        book.save(path)

        loader = ExcelLoader()
        for limit in (2, None):
            source = loader.load(path, max_rows=limit)
            assert [s.name for s in source.sheets] == ["기록", "빈시트"]
            assert source.sheets[1].frame.empty
            expected = pd.read_excel(path, engine="openpyxl", header=None, dtype=object, nrows=limit)
            pd.testing.assert_frame_equal(source.sheets[0].frame, expected)
            assert SheetDetector().select(source).name == "기록"


def test_excel_loader_retries_incompatible_files_with_openpyxl(tmp_path, monkeypatch):
    path = tmp_path / "data.xlsx"
    pd.DataFrame({"사번": ["001"]}).to_excel(path, index=False)
    read_excel = pd.read_excel
    engines = []

    def read(path, *, engine, **kwargs):
        engines.append(engine)
        if engine == "calamine":
            raise ValueError("Unsupported workbook")
        return read_excel(path, engine=engine, **kwargs)

    monkeypatch.setattr(pd, "read_excel", read)
    assert ExcelLoader().load(path).sheets[0].frame.iloc[1, 0] == "001"
    assert engines[-1] == "openpyxl"


def test_preview_cache_is_scoped_to_file_version_and_limit_and_never_used_for_full_data(tmp_path):
    file = tmp_path / "table.csv"
    file.write_text("id,value\n001,A\n002,B\n", encoding="utf-8")
    loader = PreviewLoader()
    preview = loader.load(file, max_rows=2)
    assert loader.load(file, max_rows=2) is preview
    assert len(loader.load(file, max_rows=1).sheets[0].frame) == 1
    preview = loader.load(file, max_rows=2)
    assert len(loader.load(file).sheets[0].frame) == 3
    file.write_text("id,value\n001,changed\n002,B\n", encoding="utf-8")
    changed = loader.load(file, max_rows=2)
    assert changed is not preview
    assert changed.sheets[0].frame.iloc[1, 1] == "changed"
    loader.clear()
    assert loader.load(file, max_rows=2) is not changed


def test_excel_escapes_are_literal_in_preview_and_full_reads(tmp_path):
    path = tmp_path / "keys.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "키"
    sheet.append(["사번", "비고"])
    sheet.append(["_x0041_", "줄_x000D_바꿈"])
    sheet.append(["A", "둘째"])
    book.save(path)
    loader = ExcelLoader()
    for names in (None, ["키"]):
        for max_rows in (2, None):
            frame = loader.load(path, max_rows=max_rows, sheet_names=names).sheets[0].frame
            assert frame.iloc[1].tolist() == ["_x0041_", "줄_x000D_바꿈"]


def test_listing_and_reading_selected_sheets_skip_other_data(tmp_path, monkeypatch):
    pytest.importorskip("python_calamine")
    path = tmp_path / "selection.xlsx"
    book = Workbook()
    book.active.title = "가"
    book.create_sheet("나")
    book.create_sheet("다")
    for sheet in book:
        sheet.append(["사번", "시트"])
        sheet.append(["001", sheet.title])
        sheet.append(["002", sheet.title])
    book.save(path)
    opened = []
    original = ZipFile.open

    def track_open(self, name, *args, **kwargs):
        opened.append(getattr(name, "filename", name))
        return original(self, name, *args, **kwargs)

    monkeypatch.setattr(ZipFile, "open", track_open)
    loader = ExcelLoader()
    assert loader.sheet_names(path) == ("가", "나", "다")
    assert not any(name.startswith("xl/worksheets/") for name in opened)
    selected = loader.load(path, sheet_names=["다", "가", "다"])
    assert [s.name for s in selected.sheets] == ["가", "다"]
    assert selected.sheets[1].frame.iloc[1].tolist() == ["001", "다"]
    assert "xl/worksheets/sheet1.xml" in opened
    assert "xl/worksheets/sheet2.xml" not in opened
    assert "xl/worksheets/sheet3.xml" in opened
    assert loader.load(path, sheet_names=["없는 시트"]).sheets == ()


def test_csv_sheet_name_does_not_require_full_read(tmp_path):
    path = tmp_path / "내역.csv"
    path.write_text("id,value\n001,A\n002,B\n", encoding="utf-8")
    loader = ExcelLoader()
    assert loader.sheet_names(path) == ("내역",)
    assert loader.load(path, sheet_names=["other"]).sheets == ()
    selected = loader.load(path, max_rows=2, sheet_names=["내역"])
    assert selected.sheets[0].frame.iloc[1].tolist() == ["001", "A"]
