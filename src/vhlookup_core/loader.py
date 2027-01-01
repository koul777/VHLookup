from __future__ import annotations

import posixpath
import re
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import TypeVar
from zipfile import BadZipFile, ZipFile

import pandas as pd
from openpyxl.xml.functions import fromstring

from vhlookup_core.models import SheetData, WorkbookSource


_T = TypeVar("_T")
_EXCEL_ESCAPE = re.compile(rb"_x[0-9a-fA-F]{4}_")


def _sheet_parts(archive: ZipFile, selected: Sequence[str] | None) -> list[str]:
    if selected is None:
        return [name for name in archive.namelist() if name.startswith("xl/worksheets/") and name.endswith(".xml")]
    # Sheet IDs and physical file numbers need not match after a sheet is moved.
    workbook = fromstring(archive.read("xl/workbook.xml"))
    relationships = fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    id_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    ids = {s.get(id_attr) for s in workbook.findall("{*}sheets/{*}sheet") if s.get("name") in selected}
    return [
        posixpath.normpath(posixpath.join("xl", rel.get("Target"))).lstrip("/")
        for rel in relationships if rel.get("Id") in ids and rel.get("Type", "").endswith("/worksheet")
    ]


def _needs_openpyxl(path: Path, preview: bool, selected: Sequence[str] | None) -> bool:
    """Keep preview and full reads consistent for literal strings like _x0041_."""
    try:
        with ZipFile(path) as archive:
            parts = _sheet_parts(archive, selected)
            # Reading only the prefix with openpyxl is fast when dimensions
            # exist. Without them it scans the sheet before returning row 1.
            if preview:
                for name in parts:
                    with archive.open(name) as part:
                        if b"<dimension " not in part.read(4096):
                            break
                else:
                    return True
            if "xl/sharedStrings.xml" in archive.namelist():
                parts.append("xl/sharedStrings.xml")
            # Calamine decodes Excel escape sequences even inside identifiers.
            # Scan in bounded chunks, including tokens crossing a chunk boundary.
            for name in parts:
                with archive.open(name) as part:
                    tail = b""
                    while chunk := part.read(512 * 1024):
                        data = tail + chunk
                        if b"_x" in data and _EXCEL_ESCAPE.search(data):
                            return True
                        tail = data[-6:]
    except (BadZipFile, KeyError, SyntaxError):
        return True
    return False


class ExcelLoader:
    """Loads workbook-like local files without mutating originals."""

    excel_suffixes = {".xlsx", ".xlsm"}
    csv_suffixes = {".csv"}
    encodings = ("utf-8-sig", "utf-8", "cp949", "euc-kr")

    def sheet_names(self, path: str | Path) -> tuple[str, ...]:
        """Read the workbook directory without converting sheet data to frames."""
        file_path = Path(path)
        if not file_path.exists():
            raise FileNotFoundError(file_path)
        if file_path.suffix.lower() in self.csv_suffixes:
            return (file_path.stem,)
        if file_path.suffix.lower() not in self.excel_suffixes:
            raise ValueError(f"Unsupported file type: {file_path.suffix}")

        def names(engine: str) -> tuple[str, ...]:
            with pd.ExcelFile(file_path, engine=engine) as book:
                return tuple(book.sheet_names)

        return self._with_excel_engine(names)

    def load(
        self, path: str | Path, max_rows: int | None = None, sheet_names: Sequence[str] | None = None
    ) -> WorkbookSource:
        file_path = Path(path)
        if not file_path.exists():
            raise FileNotFoundError(file_path)
        suffix = file_path.suffix.lower()
        if suffix in self.excel_suffixes:
            sheets = self._read_sheets(file_path, max_rows, sheet_names)
            return WorkbookSource(
                path=file_path,
                sheets=tuple(SheetData(name=name, frame=frame) for name, frame in sheets.items()),
            )
        if suffix in self.csv_suffixes:
            if sheet_names is not None and file_path.stem not in sheet_names:
                return WorkbookSource(path=file_path, sheets=())
            return self._load_csv(file_path, max_rows=max_rows)
        raise ValueError(f"Unsupported file type: {file_path.suffix}")

    def _read_sheets(
        self, path: Path, max_rows: int | None, sheet_names: Sequence[str] | None
    ) -> dict[str, pd.DataFrame]:
        def read(engine: str) -> dict[str, pd.DataFrame]:
            if sheet_names is None:
                return pd.read_excel(path, engine=engine, sheet_name=None, header=None, dtype=object, nrows=max_rows)
            with pd.ExcelFile(path, engine=engine) as book:
                selected = set(sheet_names)
                names = [name for name in book.sheet_names if name in selected]
                if not names:
                    return {}
                return pd.read_excel(book, sheet_name=names, header=None, dtype=object, nrows=max_rows)

        return self._with_excel_engine(read, path, max_rows is not None, sheet_names)

    @staticmethod
    def _with_excel_engine(
        read: Callable[[str], _T],
        path: Path | None = None,
        preview: bool = False,
        selected: Sequence[str] | None = None,
    ) -> _T:
        try:
            from python_calamine import CalamineError
        except ImportError:
            return read("openpyxl")
        if path is not None and _needs_openpyxl(path, preview, selected):
            return read("openpyxl")
        try:
            return read("calamine")
        except (CalamineError, ImportError, ValueError, OverflowError):
            return read("openpyxl")

    def _load_csv(self, path: Path, max_rows: int | None = None) -> WorkbookSource:
        last_error: Exception | None = None
        for encoding in self.encodings:
            try:
                frame = pd.read_csv(path, header=None, dtype=object, encoding=encoding, nrows=max_rows)
                return WorkbookSource(path=path, sheets=(SheetData(name=path.stem, frame=frame),))
            except UnicodeDecodeError as exc:
                last_error = exc
        if last_error is not None:
            raise last_error
        raise ValueError(f"Could not load CSV: {path}")


class PreviewLoader(ExcelLoader):
    """Share read-only samples within one dialog. Full runs always read the file."""

    def __init__(self) -> None:
        self._samples: dict[Path, tuple[tuple[int, int, int], WorkbookSource]] = {}

    def load(
        self, path: str | Path, max_rows: int | None = None, sheet_names: Sequence[str] | None = None
    ) -> WorkbookSource:
        if max_rows is None or sheet_names is not None:
            return super().load(path, max_rows=max_rows, sheet_names=sheet_names)
        file = Path(path)
        stat = file.stat()
        version = (stat.st_mtime_ns, stat.st_size, max_rows)
        cached = self._samples.get(file)
        if cached is not None and cached[0] == version:
            return cached[1]
        source = super().load(file, max_rows=max_rows)
        self._samples[file] = (version, source)
        return source

    def clear(self) -> None:
        self._samples.clear()
