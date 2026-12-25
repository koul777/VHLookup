from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from vhlookup_core.excel_comments import make_comment
from vhlookup_core.excel_output import workbook_writer, write_frame
from vhlookup_core.header import NO_TITLE_WARNING, HeaderDetector
from vhlookup_core.loader import ExcelLoader
from vhlookup_core.normalization import display_value, is_blank, normalize_header
from vhlookup_core.privacy import (
    BIRTHDATE_KEYWORDS,
    BIRTHDATE_SUFFIX,
    BIRTHDATE_VALUE_PATTERN,
    EMAIL_RE,
    LICENSE_HEADERS,
    PHONE_HEADERS,
    PHONE_RE,
    PHONE_SHORT_HEADERS,
    RRN_RE,
    header_has,
    is_person_column,
)
from vhlookup_core.sheet import SheetDetector, left_out_message


SHEET_MASKED = "마스킹결과"
SHEET_GUIDE = "먼저확인"
SHEET_RECORDS = "마스킹내역"
WIDTH_SCAN_ROW_LIMIT = 200
LARGE_MASKED_CELL_THRESHOLD = 200_000
LARGE_MASKED_MARK_CELL_LIMIT = 20_000
ProgressCallback = Callable[[int, str], None]

NAME_HEADERS = ("성명", "이름", "직원명", "담당자", "담당자명", "대상자명", "신청자명", "예금주")
EMAIL_HEADERS = ("이메일", "메일", "email", "e-mail")
RRN_HEADERS = ("주민등록", "주민번호", "외국인등록", "외국인번호", "고유식별", "rrn")
PASSPORT_HEADERS = ("여권", "passport")
ACCOUNT_HEADERS = ("계좌", "계좌번호", "통장번호", "카드번호", "account")
ADDRESS_HEADERS = ("주소", "거주지", "소재지", "본적", "등록기준지", "address")
ID_HEADERS = ("사번", "직원번호", "사원번호", "인사번호", "공무원번호", "학번", "회원번호", "차량번호", "직원id", "로그인id", "employeeid", "employee_id")
GENDER_HEADERS = ("성별", "남녀", "gender", "sex")
AGE_HEADERS = ("나이", "연령", "만나이", "age")
BIRTHDATE_HEADERS = ("생년월일", "생년", "생일", "출생일", "출생연", "출생년", "birth", "birthday", "dateofbirth", "dob")

BIRTHDATE_PREFIX_CONTEXT_RE = re.compile(
    rf"({BIRTHDATE_KEYWORDS}\s*[:：]?\s*)({BIRTHDATE_VALUE_PATTERN})",
    re.IGNORECASE,
)
BIRTHDATE_SUFFIX_CONTEXT_RE = re.compile(
    rf"({BIRTHDATE_VALUE_PATTERN})\s*({BIRTHDATE_SUFFIX})",
    re.IGNORECASE,
)
USER_SELECTED_TYPE = "사용자 지정"
TITLE_ADVICE = (
    "제목 줄이 없는 파일이면 이름이 가려지지 않으니, 원본 첫 줄에 '성명', '연락처' 같은 제목을 넣고 다시 실행하세요."
)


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
        if metadata["no_title_row"] and not result.summary["title_notice"]:
            result.summary["title_notice"] = f"제목 줄이 보이지 않아 표의 첫 줄을 제목으로 보았습니다. {TITLE_ADVICE}"
        return result

    def load_table(self, path: str | Path, max_rows: int | None = None) -> tuple[pd.DataFrame, dict[str, Any]]:
        return self._load_table(path, max_rows=max_rows)

    def detect_maskable_columns(self, frame: pd.DataFrame) -> dict[str, list[str]]:
        detected: dict[str, list[str]] = {}
        for column in frame.columns:
            types = self._types_for_column(str(column))
            # 뒤쪽 한 칸에만 있어도 빠뜨리지 않도록 끝까지 본다.
            values = frame[column].drop_duplicates()
            types.update(self._types_from_values(values))
            if is_person_column(column, values):
                types.add("이름")
            if types:
                detected[str(column)] = sorted(types)
        return detected

    def _types_from_values(self, values: pd.Series) -> set[str]:
        types: set[str] = set()
        all_value_types = {"주민등록번호", "연락처", "이메일", "생년월일"}
        for value in values:
            if is_blank(value):
                continue
            text = display_value(value)
            if RRN_RE.search(text):
                types.add("주민등록번호")
            if PHONE_RE.search(text):
                types.add("연락처")
            if EMAIL_RE.search(text):
                types.add("이메일")
            if BIRTHDATE_PREFIX_CONTEXT_RE.search(text) or BIRTHDATE_SUFFIX_CONTEXT_RE.search(text):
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
        records: list[dict[str, Any]] = []
        detected = self.detect_maskable_columns(frame)
        if selected_columns is None:
            target_columns = list(detected.keys())
        else:
            selected_set = {str(column) for column in selected_columns}
            target_columns = [str(column) for column in frame.columns if str(column) in selected_set]
        column_positions = {str(column): index for index, column in enumerate(frame.columns)}

        column_count = max(len(target_columns), 1)
        for target_index, column in enumerate(target_columns):
            self._emit_progress(
                progress_callback,
                18 + int(target_index / column_count * 58),
                f"마스킹 중: {column}",
            )
            column_index = column_positions[column]
            column_types = detected.get(column, [USER_SELECTED_TYPE])
            masked[column] = masked[column].astype(object)
            for row_index, value in masked[column].items():
                if is_blank(value):
                    continue
                text = display_value(value)
                masked.at[row_index, column] = "*" * len(text)
                for masking_type in column_types:
                    records.append(
                        {
                            "행 번호": int(row_index) + 2,
                            "컬럼명": str(column),
                            "마스킹 유형": masking_type,
                            "처리 내용": self._action_text(masking_type),
                            "_row_index": int(row_index),
                            "_column_index": int(column_index),
                        }
                    )
            self._emit_progress(
                progress_callback,
                18 + int((target_index + 1) / column_count * 58),
                f"마스킹 완료: {column}",
            )

        record_frame = pd.DataFrame(records)
        public_records = (
            record_frame.drop(columns=["_row_index", "_column_index"])
            if not record_frame.empty
            else pd.DataFrame(columns=["행 번호", "컬럼명", "마스킹 유형", "처리 내용"])
        )
        titles = {str(column): self._mask_title(str(column)) for column in frame.columns}
        masked.columns = [titles[str(column)] for column in masked.columns]
        public_records["컬럼명"] = public_records["컬럼명"].map(titles)
        summary = {
            "workflow": "개인정보 마스킹",
            "row_count": len(masked),
            "column_count": len(masked.columns),
            "masked_cell_count": int(record_frame[["_row_index", "_column_index"]].drop_duplicates().shape[0])
            if not record_frame.empty
            else 0,
            "masking_record_count": len(record_frame),
            "masked_columns": ", ".join(titles[column] for column in target_columns),
            "auto_detected_columns": ", ".join(titles[column] for column in detected),
            "title_notice": f"제목 줄에 전화번호 같은 개인정보가 있어 가렸습니다. {TITLE_ADVICE}"
            if any(title != name for name, title in titles.items())
            else "",
        }
        result = PrivacyMaskingResult(masked_frame=masked, records=public_records, summary=summary)
        object.__setattr__(result, "_internal_records", record_frame)
        return result

    def write_xlsx(
        self,
        path: str | Path,
        output_path: str | Path,
        selected_columns: list[str] | None = None,
        progress_callback: ProgressCallback | None = None,
        notices: list[str] | None = None,
    ) -> Path:
        result = self.mask_file(path, selected_columns=selected_columns, progress_callback=progress_callback)
        if notices is not None:
            notices.extend(str(result.summary[name]) for name in ("left_out_message", "title_notice") if result.summary[name])
        output = Path(output_path)
        self._emit_progress(progress_callback, 82, "마스킹 결과 엑셀 저장 중")
        with workbook_writer(output, (path,)) as writer:
            write_frame(writer, result.masked_frame, SHEET_MASKED)
            write_frame(writer, result.records, SHEET_RECORDS)
            self._style_workbook(writer.book)
            self._mark_masked_cells(writer.book, result)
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
            "left_out_message": left_out_message(sheet),
            "no_title_row": NO_TITLE_WARNING in detection.warnings,
        }

    def _types_for_column(self, column: str) -> set[str]:
        types: set[str] = set()
        if header_has(column, NAME_HEADERS):
            types.add("이름")
        if header_has(column, PHONE_HEADERS) or normalize_header(column) in PHONE_SHORT_HEADERS:
            types.add("연락처")
        if header_has(column, EMAIL_HEADERS):
            types.add("이메일")
        if header_has(column, RRN_HEADERS):
            types.add("주민등록번호")
        if header_has(column, PASSPORT_HEADERS):
            types.add("여권번호")
        if header_has(column, LICENSE_HEADERS):
            types.add("운전면허번호")
        if header_has(column, ACCOUNT_HEADERS):
            types.add("계좌번호")
        if header_has(column, ADDRESS_HEADERS):
            types.add("주소")
        if header_has(column, ID_HEADERS):
            types.add("식별번호")
        if header_has(column, GENDER_HEADERS):
            types.add("성별")
        if header_has(column, AGE_HEADERS):
            types.add("나이")
        if header_has(column, BIRTHDATE_HEADERS):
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

    def _mark_masked_cells(self, workbook, result: PrivacyMaskingResult) -> None:
        records = getattr(result, "_internal_records", pd.DataFrame())
        if records.empty or SHEET_MASKED not in workbook.sheetnames:
            return
        sheet = workbook[SHEET_MASKED]
        fill = PatternFill("solid", fgColor="FDE68A")
        grouped = records.groupby(["_row_index", "_column_index"])["마스킹 유형"].apply(lambda values: ", ".join(sorted(set(values))))
        cell_count = len(result.masked_frame) * max(len(result.masked_frame.columns), 1)
        remaining_marks = LARGE_MASKED_MARK_CELL_LIMIT if cell_count > LARGE_MASKED_CELL_THRESHOLD else None
        for (row_index, column_index), masking_types in grouped.items():
            if remaining_marks == 0:
                return
            cell = sheet.cell(row=int(row_index) + 2, column=int(column_index) + 1)
            cell.fill = fill
            cell.comment = make_comment(f"개인정보 마스킹 적용\n유형: {masking_types}\n원본 값은 결과 파일에 저장하지 않았습니다.")
            if remaining_marks is not None:
                remaining_marks -= 1

    def _style_workbook(self, workbook) -> None:
        header_fill = PatternFill("solid", fgColor="1F6F5F")
        header_font = Font(color="FFFFFF", bold=True)
        for sheet in workbook.worksheets:
            sheet.freeze_panes = "A2"
            if sheet.max_row > 1 and sheet.max_column > 0:
                sheet.auto_filter.ref = sheet.dimensions
            for cell in sheet[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for column_cells in sheet.iter_cols(max_row=min(sheet.max_row, WIDTH_SCAN_ROW_LIMIT + 1)):
                max_length = 0
                column_letter = get_column_letter(column_cells[0].column)
                for cell in column_cells:
                    value = "" if cell.value is None else str(cell.value)
                    max_length = max(max_length, min(len(value), 42))
                sheet.column_dimensions[column_letter].width = max(10, min(max_length + 2, 44))

    def _mask_title(self, title: str) -> str:
        """제목 줄이 없는 명단은 첫 사람의 자료가 열 이름이 된다. 번호와 전자우편은 열 이름에서도 가린다."""
        for pattern in (RRN_RE, PHONE_RE, EMAIL_RE):
            title = pattern.sub(lambda found: "*" * len(found.group()), title)
        title = BIRTHDATE_PREFIX_CONTEXT_RE.sub(lambda found: found.group(1) + "*" * len(found.group(2)), title)
        return BIRTHDATE_SUFFIX_CONTEXT_RE.sub(lambda found: "*" * len(found.group(1)) + found.group(2), title)

    def _action_text(self, masking_type: str) -> str:
        if masking_type == USER_SELECTED_TYPE:
            return "사용자가 선택한 컬럼의 값을 글자 수만큼 *로 가렸습니다."
        return f"{masking_type} 컬럼으로 인식되어 값을 글자 수만큼 *로 가렸습니다."
