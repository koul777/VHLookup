from __future__ import annotations

from collections import Counter
from collections.abc import Iterable
import csv
import io
from itertools import islice
from pathlib import Path

from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
import pandas as pd

from vhlookup_core.models import SheetData, ValidationIssue, WorkbookSource


class FileReadError(ValueError):
    """담당자에게 그대로 보여 줄 읽기 오류. 파일 이름과 할 일만 적고 칸에 든 내용은 적지 않는다."""


def file_labels(files: Iterable[str | Path]) -> dict[Path, str]:
    """결과와 안내에 적을 파일 이름. 부서별 폴더에 같은 이름으로 든 파일은 "1본부/제출.xlsx"처럼 폴더까지 적어 구분한다."""
    labels = {path: path.name for path in map(Path, files)}
    for depth in range(2, max((len(path.parts) for path in labels), default=0) + 1):
        count = Counter(labels.values())
        same = [path for path, label in labels.items() if count[label] > 1]
        if not same:
            break
        for path in same:
            labels[path] = "/".join(path.parts[-depth:])
    return labels


def failed_file_issue(path: Path, exc: Exception, label: str = "") -> ValidationIssue:
    """읽지 못해 결과에서 빠진 파일을 알리는 항목."""
    if isinstance(exc, FileReadError):
        reason = str(exc)
    elif isinstance(exc, FileNotFoundError):
        reason = "파일을 옮겼거나 이름을 바꿨는지 확인하세요."
    elif isinstance(exc, PermissionError):
        reason = "다른 프로그램이 쓰고 있습니다. 엑셀에서 닫은 뒤 다시 실행하세요."
    else:
        reason = "암호, 손상, 지원하지 않는 형식인지 확인한 뒤 다시 실행하세요."
    return ValidationIssue(
        issue_type="file_processing_failed",
        message=f"이 파일은 결과에서 빠졌습니다. {reason}",
        severity="error",
        file_name=label or path.name,
        details={"error": str(exc)},
    )


def data_files(folder: str | Path, suffixes: set[str]) -> list[Path]:
    """폴더 안의 자료 파일. 엑셀이 열어 둔 파일 옆에 만드는 "~$이름.xlsx"는 자료가 아니라 뺀다."""
    folder_path = Path(folder)
    if not folder_path.exists():
        raise FileNotFoundError(f"폴더를 찾지 못했습니다: {folder_path}. 폴더를 다시 선택하세요.")
    return sorted(
        path
        for path in folder_path.iterdir()
        if path.is_file() and path.suffix.lower() in suffixes and not path.name.startswith("~$")
    )


class ExcelLoader:
    """Loads workbook-like local files without mutating originals."""

    excel_suffixes = {".xlsx", ".xlsm"}
    csv_suffixes = {".csv"}
    encodings = ("utf-8-sig", "utf-8", "cp949", "euc-kr")
    # 칸에 적힌 NA, NULL, None은 글자로 둔다. 빈칸과 엑셀 오류값만 빈칸으로 읽는다.
    blank_options = {"keep_default_na": False, "na_values": ["", "#N/A"]}
    resave_guide = "엑셀에서 열어 '다른 이름으로 저장'에서 .xlsx를 고른 뒤 그 파일을 선택하세요."

    def load(self, path: str | Path, max_rows: int | None = None) -> WorkbookSource:
        file_path = Path(path)
        if not file_path.exists():
            raise FileNotFoundError(f"파일을 찾지 못했습니다: {file_path}. 파일을 옮겼거나 이름을 바꿨는지 확인하세요.")
        suffix = file_path.suffix.lower()
        if suffix in self.excel_suffixes:
            return self._load_excel(file_path, max_rows=max_rows)
        if suffix in self.csv_suffixes:
            return self._load_csv(file_path, max_rows=max_rows)
        if suffix == ".xls":
            raise FileReadError(f"예전 엑셀 형식(.xls)은 읽지 못합니다: {file_path.name}. {self.resave_guide}")
        raise FileReadError(f"엑셀(.xlsx, .xlsm)과 CSV 파일만 읽습니다: {file_path.name}. 다른 파일을 선택하세요.")

    def _load_excel(self, path: Path, max_rows: int | None = None) -> WorkbookSource:
        with path.open("rb") as file:
            head = file.read(4)
        if head == b"\xd0\xcf\x11\xe0":
            raise FileReadError(f"암호가 걸렸거나 예전 형식(.xls)인 파일입니다: {path.name}. 암호를 풀고 {self.resave_guide}")
        try:
            sheets = pd.read_excel(
                path, sheet_name=None, header=None, dtype=object, nrows=max_rows, engine="openpyxl", **self.blank_options
            )
        except (OSError, MemoryError):
            raise
        except Exception as exc:
            raise FileReadError(
                f"엑셀 파일로 읽지 못했습니다: {path.name}. 파일이 손상됐거나 문서 보안이 걸렸을 수 있습니다. {self.resave_guide}"
            ) from exc
        return WorkbookSource(
            path=path,
            sheets=tuple(SheetData(name=name, frame=frame) for name, frame in sheets.items()),
        )

    def _load_csv(self, path: Path, max_rows: int | None = None) -> WorkbookSource:
        data = path.read_bytes()
        for encoding in self.encodings:
            try:
                # 엑셀이 받지 않는 제어 문자가 있으면 결과를 저장할 때 멈춘다. 세로 탭과 쪽 나눔은 띄어쓰기로 바꾼다.
                text = ILLEGAL_CHARACTERS_RE.sub(
                    lambda found: " " if found[0] in "\v\f" else "", data.decode(encoding)
                )
                rows = [row for row in csv.reader(io.StringIO(text, newline="")) if row]
                if not rows:
                    raise FileReadError(f"내용이 없는 파일입니다: {path.name}. 원본에 자료가 있는지 확인하세요.")
                # 제목 줄은 칸 수가 자료보다 적다. 가장 긴 줄에 맞춰 빈칸을 채운다.
                width = max((len(row) for row in rows), default=0)
                frame = pd.DataFrame(
                    [row + [""] * (width - len(row)) for row in islice(rows, max_rows)], dtype=object
                )
                frame = frame.mask(frame.isin(self.blank_options["na_values"]))
                return WorkbookSource(path=path, sheets=(SheetData(name=path.stem, frame=frame),))
            except UnicodeDecodeError:
                continue
        raise FileReadError(
            f"CSV 파일의 글자를 읽지 못했습니다: {path.name}. 엑셀에서 열어 'CSV UTF-8(쉼표로 분리)'로 다시 저장한 뒤 선택하세요."
        )
