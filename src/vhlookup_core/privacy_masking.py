from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill

from vhlookup_core.excel_comments import make_comment
from vhlookup_core.header import HeaderDetector
from vhlookup_core.loader import ExcelLoader
from vhlookup_core.normalization import display_value, is_blank, normalize_header
from vhlookup_core.report_sheet import ReportSheet
from vhlookup_core.sheet import SheetDetector


SHEET_MASKED = "마스킹결과"
SHEET_GUIDE = "먼저확인"
SHEET_RECORDS = "마스킹내역"
LARGE_MASKED_CELL_THRESHOLD = 200_000
LARGE_MASKED_MARK_CELL_LIMIT = 20_000
ProgressCallback = Callable[[int, str], None]

NAME_HEADERS = ("성명", "이름", "직원명", "담당자", "담당자명", "대상자명", "신청자명", "예금주")
PHONE_HEADERS = ("연락처", "전화번호", "휴대폰", "핸드폰", "내선번호", "phone", "mobile")
EMAIL_HEADERS = ("이메일", "메일", "email", "e-mail")
RRN_HEADERS = ("주민등록", "주민번호", "외국인등록", "외국인번호", "고유식별", "rrn")
ACCOUNT_HEADERS = ("계좌", "계좌번호", "account")
ADDRESS_HEADERS = ("주소", "거주지", "소재지", "address")
ID_HEADERS = ("사번", "직원번호", "학번", "회원번호", "employeeid", "employee_id")
GENDER_HEADERS = ("성별", "남녀", "gender", "sex")
AGE_HEADERS = ("나이", "연령", "만나이", "age")
BIRTHDATE_HEADERS = ("생년월일", "생년", "생일", "출생일", "출생연월일", "birth", "birthday", "dateofbirth", "dob")

RRN_RE = re.compile(r"(?<!\d)(\d{6})-?([1-8])(\d{6})(?!\d)")
PHONE_RE = re.compile(r"(?<!\d)(0\d{1,2})-?(\d{3,4})-?(\d{4})(?!\d)")
EMAIL_RE = re.compile(r"([\w.+-]+)@([\w-]+(?:\.[\w-]+)+)")
BIRTHDATE_KEYWORDS = r"(?:생년월일|생년|생일|출생일|출생연월일|birth\s*date|birthday|date\s*of\s*birth|dob)"
BIRTHDATE_VALUE_PATTERN = (
    r"(?:\d{4}[./-]\d{1,2}[./-]\d{1,2}"
    r"|\d{2}[./-]\d{1,2}[./-]\d{1,2}"
    r"|\d{2,4}\s*년\s*\d{1,2}\s*월\s*\d{1,2}\s*일"
    r"|\d{8}"
    r"|\d{6})"
)
BIRTHDATE_PREFIX_CONTEXT_RE = re.compile(
    rf"({BIRTHDATE_KEYWORDS}\s*[:：]?\s*)({BIRTHDATE_VALUE_PATTERN})",
    re.IGNORECASE,
)
BIRTHDATE_SUFFIX_CONTEXT_RE = re.compile(
    rf"({BIRTHDATE_VALUE_PATTERN})\s*(생|출생)",
    re.IGNORECASE,
)
MASK_DETECTION_SAMPLE_ROWS = 200
USER_SELECTED_TYPE = "사용자 지정"


@dataclass(frozen=True)
class PrivacyMaskingResult:
    masked_frame: pd.DataFrame
    records: pd.DataFrame
    summary: dict[str, Any]


class PrivacyMaskingEngine:
    def __init__(
        self,
        loader: ExcelLoader | None = None,
        header_detector: HeaderDetector | None = None,
        sheet_detector: SheetDetector | None = None,
    ) -> None:
        self.loader = loader or ExcelLoader()
        self.header_detector = header_detector or HeaderDetector()
        self.sheet_detector = sheet_detector or SheetDetector(self.header_detector)

    def mask_file(
        self,
        path: str | Path,
        selected_columns: list[str] | None = None,
        progress_callback: ProgressCallback | None = None,
    ) -> PrivacyMaskingResult:
        self._emit_progress(progress_callback, 8, "원본 파일 읽는 중")
        table, metadata = self._load_table(path)
        self._emit_progress(progress_callback, 18, "개인정보 패턴 찾는 중")
        result = self.mask_frame(table, selected_columns=selected_columns, progress_callback=progress_callback)
        result.summary.update(metadata)
        return result

    def load_table(self, path: str | Path, max_rows: int | None = None) -> tuple[pd.DataFrame, dict[str, Any]]:
        return self._load_table(path, max_rows=max_rows)

    def detect_maskable_columns(self, frame: pd.DataFrame) -> dict[str, list[str]]:
        detected: dict[str, list[str]] = {}
        sample = frame.head(MASK_DETECTION_SAMPLE_ROWS)
        for column in frame.columns:
            types = self._types_for_column(str(column))
            types.update(self._types_from_values(sample[column]))
            if types:
                detected[str(column)] = sorted(types)
        return detected

    def _types_from_values(self, values: pd.Series) -> set[str]:
        types: set[str] = set()
        all_value_types = {"주민등록번호", "연락처", "이메일", "생년월일"}
        for value in values:
            text = display_value(value)
            if not text:
                continue
            if "주민등록번호" not in types and RRN_RE.search(text):
                types.add("주민등록번호")
            if "연락처" not in types and PHONE_RE.search(text):
                types.add("연락처")
            if "이메일" not in types and "@" in text and EMAIL_RE.search(text):
                types.add("이메일")
            if "생년월일" not in types and (
                BIRTHDATE_PREFIX_CONTEXT_RE.search(text) or BIRTHDATE_SUFFIX_CONTEXT_RE.search(text)
            ):
                types.add("생년월일")
            if types >= all_value_types:
                break
        return types

    def mask_frame(
        self,
        frame: pd.DataFrame,
        selected_columns: list[str] | None = None,
        progress_callback: ProgressCallback | None = None,
    ) -> PrivacyMaskingResult:
        masked = frame.copy()
        record_frames: list[pd.DataFrame] = []
        masked_cell_count = 0
        detected = self.detect_maskable_columns(frame)
        if selected_columns is None:
            target_columns = list(detected.keys())
        else:
            selected_set = {str(column) for column in selected_columns}
            target_columns = [str(column) for column in frame.columns if str(column) in selected_set]

        column_count = max(len(target_columns), 1)
        for target_index, column in enumerate(target_columns):
            self._emit_progress(
                progress_callback,
                18 + int(target_index / column_count * 58),
                f"마스킹 중: {column}",
            )
            column_types = detected.get(column, [USER_SELECTED_TYPE])
            masked_values: list[object] = []
            row_numbers: list[int] = []
            for row_index, value in frame[column].items():
                text = display_value(value)
                masked_values.append("*" * len(text) if text else value)
                if text:
                    row_numbers.append(int(row_index) + 2)
            masked[column] = pd.Series(masked_values, index=frame.index, dtype=object)

            # Each non-empty cell produces one record per detected type, in
            # column, source row and type order. No source values enter the log.
            if row_numbers:
                masked_cell_count += len(row_numbers)
                actions = [self._action_text(kind) for kind in column_types]
                record_frames.append(pd.DataFrame({
                    "행 번호": pd.Index(row_numbers).repeat(len(column_types)),
                    "컬럼명": column,
                    "마스킹 유형": column_types * len(row_numbers),
                    "처리 내용": actions * len(row_numbers),
                }))
            self._emit_progress(
                progress_callback,
                18 + int((target_index + 1) / column_count * 58),
                f"마스킹 완료: {column}",
            )

        public_records = (
            pd.concat(record_frames, ignore_index=True)
            if record_frames
            else pd.DataFrame(columns=["행 번호", "컬럼명", "마스킹 유형", "처리 내용"])
        )
        summary = {
            "workflow": "개인정보 마스킹",
            "row_count": len(masked),
            "column_count": len(masked.columns),
            "masked_cell_count": masked_cell_count,
            "masking_record_count": len(public_records),
            "masked_columns": ", ".join(target_columns),
            "auto_detected_columns": ", ".join(detected.keys()),
        }
        return PrivacyMaskingResult(masked_frame=masked, records=public_records, summary=summary)

    def write_xlsx(
        self,
        path: str | Path,
        output_path: str | Path,
        selected_columns: list[str] | None = None,
        progress_callback: ProgressCallback | None = None,
    ) -> Path:
        result = self.mask_file(path, selected_columns=selected_columns, progress_callback=progress_callback)
        output = Path(output_path)
        output.parent.mkdir(parents=True, exist_ok=True)
        self._emit_progress(progress_callback, 82, "마스킹 결과 엑셀 저장 중")
        book = Workbook(write_only=True)
        masked = ReportSheet(book, SHEET_MASKED, result.masked_frame)
        records = ReportSheet(book, SHEET_RECORDS, result.records)
        self._mark_masked_cells(masked, result)
        masked.write(max_width=44)
        records.write(max_width=44)
        book.save(output)
        self._emit_progress(progress_callback, 100, "완료")
        return output

    def _emit_progress(self, callback: ProgressCallback | None, percent: int, message: str) -> None:
        if callback is None:
            return
        callback(max(0, min(int(percent), 100)), message)

    def _load_table(self, path: str | Path, max_rows: int | None = None) -> tuple[pd.DataFrame, dict[str, Any]]:
        source = self.loader.load(path, max_rows=max_rows)
        sheet = self.sheet_detector.select(source)
        detection = self.header_detector.detect(sheet)
        table = self.header_detector.apply(sheet, detection)
        return table, {
            "file_name": Path(path).name,
            "sheet_name": sheet.name,
            "header_row_number": detection.header_row_number,
            "data_start_row_number": detection.data_start_row_number,
        }

    def _types_for_column(self, column: str) -> set[str]:
        normalized = normalize_header(column)
        types: set[str] = set()
        if self._matches(normalized, NAME_HEADERS):
            types.add("이름")
        if self._matches(normalized, PHONE_HEADERS):
            types.add("연락처")
        if self._matches(normalized, EMAIL_HEADERS):
            types.add("이메일")
        if self._matches(normalized, RRN_HEADERS):
            types.add("주민등록번호")
        if self._matches(normalized, ACCOUNT_HEADERS):
            types.add("계좌번호")
        if self._matches(normalized, ADDRESS_HEADERS):
            types.add("주소")
        if self._matches(normalized, ID_HEADERS):
            types.add("식별번호")
        if self._matches(normalized, GENDER_HEADERS):
            types.add("성별")
        if self._matches(normalized, AGE_HEADERS):
            types.add("나이")
        if self._matches(normalized, BIRTHDATE_HEADERS):
            types.add("생년월일")
        return types

    def _guide_frame(self, result: PrivacyMaskingResult) -> pd.DataFrame:
        rows = [
            {"항목": "먼저 볼 내용", "내용": "첫 번째 마스킹결과 시트에서 개인정보가 가려진 결과를 확인하세요."},
            {"항목": "마스킹 셀 수", "내용": result.summary.get("masked_cell_count", 0)},
            {"항목": "마스킹 처리 건수", "내용": result.summary.get("masking_record_count", 0)},
            {"항목": "원본 파일", "내용": result.summary.get("file_name", "")},
            {"항목": "주의", "내용": "원본 파일은 수정하지 않았습니다. 결과 파일만 새로 만들었습니다."},
            {"항목": "추가 확인", "내용": "성별, 나이, 생년월일처럼 컬럼명으로 판단하는 항목은 마스킹결과 시트에서 사람이 한 번 더 확인하세요."},
        ]
        return pd.DataFrame(rows)

    def _mark_masked_cells(self, sheet: ReportSheet, result: PrivacyMaskingResult) -> None:
        if result.records.empty:
            return
        # Masking rules apply to whole columns. Prepare one message per column,
        # then visit cells in row order so the mark budget covers the same cells.
        types = result.records.groupby("컬럼명", sort=False)["마스킹 유형"].unique()
        columns = []
        marks = []
        for column, kinds in types.items():
            columns.append(result.masked_frame[column])
            labels = ", ".join(sorted(kinds))
            message = f"개인정보 마스킹 적용\n유형: {labels}\n원본 값은 결과 파일에 저장하지 않았습니다."
            marks.append((sheet.column_positions[column], message))

        fill = PatternFill("solid", fgColor="FDE68A")
        cell_count = len(result.masked_frame) * max(len(result.masked_frame.columns), 1)
        remaining_marks = LARGE_MASKED_MARK_CELL_LIMIT if cell_count > LARGE_MASKED_CELL_THRESHOLD else None
        for row, values in enumerate(zip(*columns), 2):
            for value, (column, message) in zip(values, marks):
                if remaining_marks == 0:
                    return
                if is_blank(value):
                    continue
                cell = sheet.annotated_cell(row, column)
                cell.fill = fill
                cell.comment = make_comment(message)
                if remaining_marks is not None:
                    remaining_marks -= 1

    def _matches(self, normalized: str, headers: tuple[str, ...]) -> bool:
        return any(keyword and normalize_header(keyword) in normalized for keyword in headers)

    def _action_text(self, masking_type: str) -> str:
        if masking_type == USER_SELECTED_TYPE:
            return "사용자가 선택한 컬럼의 값을 글자 수만큼 *로 가렸습니다."
        return f"{masking_type} 컬럼으로 인식되어 값을 글자 수만큼 *로 가렸습니다."
