from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from vhlookup_core.excel_comments import make_comment
from vhlookup_core.excel_output import workbook_writer, write_frame
from vhlookup_core.models import JobResult
from vhlookup_core.privacy import PrivacyScanner


SHEET_GUIDE = "먼저확인"
SHEET_RESULT = "결과"
SHEET_REVIEW = "확인사항"
SHEET_ISSUES = "확인필요"
SHEET_ERROR_ROWS = "오류행만"
SHEET_SUMMARY = "처리요약"
SHEET_MAPPING = "매핑표"
SHEET_AUTO_EVIDENCE = "자동추천근거"
SHEET_PRIVACY = "개인정보점검"

WIDTH_SCAN_ROW_LIMIT = 200
LARGE_RESULT_CELL_THRESHOLD = 200_000
LARGE_RESULT_MARK_CELL_LIMIT = 20_000

SEVERITY_LABELS = {
    "info": "안내",
    "warning": "확인",
    "error": "오류",
}

ISSUE_LABELS = {
    "auto_detection_warning": "자동탐지 확인",
    "auto_inference_warning": "자동추천 확인",
    "auto_key_warning": "기준열 확인",
    "file_processing_failed": "파일 처리 실패",
    "sheet_left_out": "넣지 않은 시트",
    "total_rows_included": "합계 줄 포함",
    "format_mismatch": "형식 불일치",
    "match_failed": "짝이 없음",
    "key_separator_differs": "표기만 다른 기준값",
    "leading_zero_matched": "앞자리 0이 다른 기준값",
    "leading_zero_unclear": "앞자리 0만 다른 기준값이 여럿",
    "leading_zero_same": "앞자리 0만 다른 값",
    "same_name_unclear": "이름이 같은 사람이 여럿",
    "shared_value_differs": "두 파일의 값이 다름",
    "repeated_key": "기준값이 겹치는 행",
    "missing_required_key": "기준값이 빈 행",
    "reference_duplicate_key": "붙일 자료 중복",
    "reference_duplicate_key_blocked": "중복이라 붙이지 않음",
    "target_duplicate_key": "기준값 중복",
    "reference_missing_required_key": "기준표 키 누락",
    "target_missing_required_key": "대상표 키 누락",
    "missing_in_target": "대상표에 없음",
    "missing_in_reference": "기준표에 없음",
    "column_present_in_other_file": "다른 파일에만 있는 열",
    "reference_only_unmatched": "한쪽 파일에만 있는 행",
    "reference_blank_key": "기준값이 빈 행",
    "reference_duplicate_added": "중복 기준값 행 추가",
    "required_column_missing": "필수 컬럼 누락",
    "required_value_missing": "필수값 누락",
    "numeric_value_invalid": "숫자 오류",
    "date_value_invalid": "날짜 오류",
    "duplicate_business_key": "중복 제출 의심",
}

ISSUE_ACTIONS = {
    "auto_detection_warning": "헤더 행과 컬럼 매칭이 맞는지 미리보기에서 확인하세요.",
    "auto_inference_warning": "자동 추천된 키 컬럼과 가져올 컬럼이 맞는지 미리보기에서 확인하세요.",
    "auto_key_warning": "행을 맞춘 기준열이 맞는지 확인하고, 다르면 '기준열'에서 직접 고르세요.",
    "file_processing_failed": "암호, 손상, 지원하지 않는 파일 형식인지 확인한 뒤 다시 처리하세요.",
    "sheet_left_out": "다른 시트도 합쳐야 하는지 확인하세요.",
    "total_rows_included": "합친 표에서 합계를 낼 때는 이 줄을 빼세요. '피벗 요약표 만들기'는 합계 줄을 빼고 계산합니다.",
    "format_mismatch": "사번, 날짜, 금액처럼 앞자리 0이나 표시 형식이 다른 컬럼을 같은 형식으로 맞추세요.",
    "match_failed": "붙일 파일에 해당 행이 없으면 빈 셀로 남는 것이 정상입니다. 기준값이 맞는지 확인하세요.",
    "key_separator_differs": "같은 대상이면 원본의 기준값을 똑같이 적은 뒤 다시 합치세요.",
    "leading_zero_matched": "같은 대상이 맞는지 확인하세요. 엑셀에서 숫자로 저장하면 앞자리 0이 사라집니다.",
    "leading_zero_unclear": "붙이지 않고 비워 두었습니다. 두 파일의 기준값을 앞자리 0까지 똑같이 적은 뒤 다시 합치세요.",
    "leading_zero_same": "같은 값으로 보았습니다. 엑셀에서 숫자로 저장하면 앞자리 0이 사라지니 0이 있는 쪽이 맞는지 확인하세요.",
    "same_name_unclear": "붙이지 않고 비워 두었습니다. 사번처럼 사람을 가려낼 열을 두 파일에 넣고 다시 합치거나 값을 직접 옮기세요.",
    "shared_value_differs": "어느 값이 맞는지 원본에서 확인하세요.",
    "repeated_key": "같은 대상이 두 번 들어간 것인지 확인하세요. 달마다 낸 자료라면 정상입니다.",
    "missing_required_key": "원본에서 기준값을 채운 뒤 다시 실행하세요.",
    "reference_duplicate_key": "붙일 자료에서 기준값이 같은 행을 정리한 뒤 다시 실행하세요.",
    "reference_duplicate_key_blocked": "어느 값이 맞는지 정할 수 없어 비워 두었습니다. 붙일 자료의 중복을 정리하세요.",
    "target_duplicate_key": "같은 기준값이 여러 행인 것이 정상인지 확인하세요.",
    "reference_missing_required_key": "기준표 키 컬럼의 빈 값을 채우세요.",
    "target_missing_required_key": "대상표 키 컬럼의 빈 값을 채우세요.",
    "missing_in_target": "제출 누락, 교육 미이수, 지급대상 제외 여부를 확인하세요.",
    "missing_in_reference": "기준명단 누락 또는 잘못 제출된 대상인지 확인하세요.",
    "column_present_in_other_file": "이 열이 없는 파일의 행은 빈칸이 정상입니다. 필요한 값인지 확인하세요.",
    "reference_only_unmatched": "한쪽 파일에만 있는 행입니다. 누락인지, 추가 대상인지 확인하세요.",
    "reference_blank_key": "원본에서 기준값을 채운 뒤 다시 합치세요.",
    "reference_duplicate_added": "맞는 행의 값을 위쪽 대상 행으로 옮기거나, 원본의 중복을 정리한 뒤 다시 합치세요.",
    "required_column_missing": "제출 양식에 필수 컬럼이 있는지 확인하세요.",
    "required_value_missing": "해당 행의 빈 필수값을 채운 뒤 다시 수합하세요.",
    "numeric_value_invalid": "금액/수량에는 숫자만 남기고 단위나 설명은 비고로 옮기세요.",
    "date_value_invalid": "날짜를 YYYY-MM-DD 또는 기관에서 정한 날짜 형식으로 맞추세요.",
    "duplicate_business_key": "같은 기관/사업/항목이 중복 제출된 것인지 확인하세요.",
}

SUMMARY_LABELS = {
    "workflow": "업무 템플릿",
    "file_count": "처리 파일 수",
    "successful_file_count": "성공 파일 수",
    "row_count": "결과 행 수",
    "column_count": "결과 열 수",
    "issue_count": "확인 필요 건수",
    "validation_issue_count": "값 검증 오류 건수",
    "mapped_column_count": "자동 매칭 컬럼 수",
    "target_rows": "대상표 행 수",
    "reference_rows": "기준표 행 수",
    "matched_rows": "매칭 성공 행 수",
    "auto_key_columns": "자동 선택 기준표 키",
    "auto_target_key_columns": "자동 선택 대상표 키",
    "auto_value_columns": "자동 선택 가져올 컬럼",
    "missing_in_target_rows": "대상표에 없는 건수",
    "missing_in_reference_rows": "기준표에 없는 건수",
    "blank_key_rows": "기준값이 빈 행 수",
    "reference_only_rows": "한쪽 파일에만 있는 행 수",
    "sort_column": "정렬 기준 열",
    "specified_order_count": "입력한 순서 값 수",
    "unmatched_value_count": "순서에 없는 값 수",
    "missing_order_value_count": "자료에 없는 순서 값 수",
    "unmatched_values": "순서에 없는 값",
    "missing_order_values": "자료에 없는 순서 값",
    "source_file": "원본 파일",
    "source_sheet": "원본 시트",
}


def _rows_text(rows: list[int]) -> int | str:
    """엑셀 행 번호를 적는다. 하나면 숫자로 두어 정렬과 필터가 되게 한다."""
    if len(rows) < 2:
        return rows[0] if rows else ""
    if rows[-1] - rows[0] == len(rows) - 1:
        return f"{rows[0]}~{rows[-1]}"
    return ", ".join(map(str, rows[:5])) + (f" 외 {len(rows) - 5}행" if len(rows) > 5 else "")


class ReportWriter:
    def write_xlsx(
        self,
        result: JobResult,
        path: str | Path,
        include_sensitive_details: bool = False,
        mark_result_cells: bool = True,
        include_privacy_scan: bool = True,
    ) -> Path:
        output_path = Path(path)
        with workbook_writer(output_path) as writer:
            write_frame(writer, result.result_frame, SHEET_RESULT)
            privacy_records = result.privacy_records or (
                PrivacyScanner().scan_frame(result.result_frame) if include_privacy_scan else []
            )
            write_frame(writer, self._review_frame(result, privacy_records, include_sensitive_details), SHEET_REVIEW)
            self._style_workbook(writer.book)
            if mark_result_cells:
                cell_count = len(result.result_frame) * max(len(result.result_frame.columns), 1)
                max_marked_cells = (
                    LARGE_RESULT_MARK_CELL_LIMIT if cell_count > LARGE_RESULT_CELL_THRESHOLD else None
                )
                self._mark_result_sheet(writer.book, result, privacy_records, max_marked_cells=max_marked_cells)
        return output_path

    def _review_frame(
        self,
        result: JobResult,
        privacy_records: list[dict[str, object]],
        include_sensitive_details: bool,
    ) -> pd.DataFrame:
        rows: list[dict[str, object]] = []
        columns = ["구분", "파일명", "시트명", "원본 행", "결과 행", "기준/컬럼", "판단 내용", "확인할 점"]

        # 담당자가 손볼 것을 맨 위에 둔다. 정상으로 맞춘 열이 앞을 채우면 빠진 파일을 놓친다.
        for issue in sorted(result.issues, key=lambda item: ("error", "warning", "info").index(item.severity)):
            row = {
                "구분": ISSUE_LABELS.get(issue.issue_type, issue.issue_type),
                "파일명": issue.file_name or "",
                "시트명": issue.sheet_name or "",
                "원본 행": issue.row_number if issue.file_name and issue.row_number else "",
                "결과 행": _rows_text([index + 2 for index in self._matching_result_indices(result.result_frame, issue)]),
                "기준/컬럼": self._issue_column_text(issue) or "",
                "판단 내용": issue.message,
                "확인할 점": ISSUE_ACTIONS.get(issue.issue_type, "원본 자료와 매핑 설정을 확인하세요."),
            }
            if include_sensitive_details:
                row["상세"] = json.dumps(issue.details, ensure_ascii=False, sort_keys=True)
            rows.append(row)

        for record in privacy_records:
            rows.append(
                {
                    "구분": "개인정보 의심",
                    "파일명": "",
                    "시트명": "",
                    "기준/컬럼": record.get("컬럼명", ""),
                    "판단 내용": f"{record.get('점검 유형', '')} {record.get('감지 건수', '')}건",
                    "확인할 점": record.get("조치 안내", "공유 전에 필요 여부를 확인하세요."),
                }
            )

        for record in result.mapping_records:
            basis_parts = [
                str(record.get(key, "")).strip()
                for key in ("기준표 컬럼", "대상표 컬럼", "원본 컬럼", "표준 컬럼")
                if str(record.get(key, "")).strip()
            ]
            rows.append(
                {
                    "구분": record.get("역할", "자동 매칭"),
                    "파일명": record.get("파일명", ""),
                    "시트명": record.get("시트명", ""),
                    "기준/컬럼": " -> ".join(basis_parts),
                    "판단 내용": record.get("추천 방식", ""),
                    "확인할 점": record.get("검토 메모", ""),
                }
            )

        if result.mapping is not None:
            for source, target in result.mapping.source_to_target.items():
                rows.append(
                    {
                        "구분": "컬럼 매칭",
                        "파일명": "",
                        "시트명": "",
                        "기준/컬럼": f"{source} -> {target}",
                        "판단 내용": "컬럼명 동의어/유사도 기준으로 맞췄습니다.",
                        "확인할 점": f"신뢰도 {result.mapping.confidence_by_target.get(target, '')}",
                    }
                )

        for key, value in result.summary.items():
            rows.append(
                {
                    "구분": "처리 요약",
                    "파일명": "",
                    "시트명": "",
                    "기준/컬럼": SUMMARY_LABELS.get(key, key),
                    "판단 내용": value,
                    "확인할 점": "",
                }
            )

        if not rows:
            rows.append(
                {
                    "구분": "확인",
                    "파일명": "",
                    "시트명": "",
                    "기준/컬럼": "",
                    "판단 내용": "추가 확인 항목이 없습니다.",
                    "확인할 점": "첫 번째 결과 시트를 확인하세요.",
                }
            )
        if include_sensitive_details and "상세" not in columns:
            columns.append("상세")
        return pd.DataFrame(rows, columns=columns)

    def _guide_frame(self, result: JobResult) -> pd.DataFrame:
        issue_frame = self._issue_frame(result, include_sensitive_details=False)
        if issue_frame.empty:
            issue_count_rows = [{"확인 유형": "확인 필요 항목 없음", "건수": 0, "우선 조치": "결과 시트를 검토한 뒤 저장하거나 공유하세요."}]
        else:
            issue_count_rows = []
            counts = issue_frame.groupby("확인 유형").size().sort_values(ascending=False)
            for issue_type, count in counts.items():
                matching = issue_frame[issue_frame["확인 유형"] == issue_type]
                issue_count_rows.append(
                    {
                        "확인 유형": issue_type,
                        "건수": int(count),
                        "우선 조치": matching.iloc[0]["우선 조치"],
                    }
                )
        privacy_records = result.privacy_records or PrivacyScanner().scan_frame(result.result_frame)
        guide_rows = [
            {
                "먼저 볼 내용": "업무 결과",
                "현재 결과": f"{len(result.result_frame)}행, {len(result.result_frame.columns)}열",
                "바로 할 일": "첫 번째 `결과` 시트에서 업무 결과를 먼저 확인하세요.",
                "관련 시트": SHEET_RESULT,
            },
            {
                "먼저 볼 내용": "개인정보 의심",
                "현재 결과": self._privacy_summary_text(privacy_records),
                "바로 할 일": "공유 전 개인정보점검 시트에서 필요 여부를 확인하세요.",
                "관련 시트": SHEET_PRIVACY,
            },
            {
                "먼저 볼 내용": "확인 필요",
                "현재 결과": f"{len(result.issues)}건",
                "바로 할 일": "확인필요 시트에서 오류, 누락, 자동추천 확인 항목을 검토하세요.",
                "관련 시트": SHEET_ISSUES,
            },
            {
                "먼저 볼 내용": "자동 매칭/추천",
                "현재 결과": f"{len(result.mapping_records)}건",
                "바로 할 일": "컬럼명이 달랐던 업무는 자동추천근거 시트에서 맞게 붙었는지 확인하세요.",
                "관련 시트": SHEET_AUTO_EVIDENCE,
            },
        ]
        if issue_count_rows:
            guide_rows.extend(
                {
                    "먼저 볼 내용": row["확인 유형"],
                    "현재 결과": f"{row['건수']}건",
                    "바로 할 일": row["우선 조치"],
                    "관련 시트": SHEET_ISSUES,
                }
                for row in issue_count_rows
            )
        return pd.DataFrame(guide_rows)

    def _issue_frame(self, result: JobResult, include_sensitive_details: bool) -> pd.DataFrame:
        rows = []
        for issue in result.issues:
            row = {
                "심각도": SEVERITY_LABELS.get(issue.severity, issue.severity),
                "확인 유형": ISSUE_LABELS.get(issue.issue_type, issue.issue_type),
                "안내 문구": issue.message,
                "파일명": issue.file_name,
                "시트명": issue.sheet_name,
                "원본 행 번호": issue.row_number,
                "컬럼명": self._issue_column_text(issue),
                "우선 조치": ISSUE_ACTIONS.get(issue.issue_type, "원본 자료와 매핑 설정을 확인하세요."),
            }
            if include_sensitive_details:
                row["상세"] = json.dumps(issue.details, ensure_ascii=False, sort_keys=True)
            rows.append(row)
        columns = ["심각도", "확인 유형", "안내 문구", "파일명", "시트명", "원본 행 번호", "컬럼명", "우선 조치"]
        if include_sensitive_details:
            columns.append("상세")
        return pd.DataFrame(rows, columns=columns)

    def _error_rows_frame(self, result: JobResult) -> pd.DataFrame:
        if result.result_frame.empty or not result.issues:
            return pd.DataFrame()

        rows = []
        seen = set()
        for issue in result.issues:
            matching_indices = self._matching_result_indices(result.result_frame, issue)
            for index in matching_indices:
                key = (index, issue.issue_type, issue.column_name, issue.row_number)
                if key in seen:
                    continue
                seen.add(key)
                row = {
                    "심각도": SEVERITY_LABELS.get(issue.severity, issue.severity),
                    "확인 유형": ISSUE_LABELS.get(issue.issue_type, issue.issue_type),
                    "안내 문구": issue.message,
                    "파일명": issue.file_name,
                    "시트명": issue.sheet_name,
                    "원본 행 번호": issue.row_number,
                    "컬럼명": self._issue_column_text(issue),
                }
                row.update(result.result_frame.loc[index].to_dict())
                rows.append(row)
        return pd.DataFrame(rows)

    def _matching_result_indices(self, frame: pd.DataFrame, issue) -> list[int]:
        result_indices = issue.details.get("result_indices") if isinstance(issue.details, dict) else None
        if isinstance(result_indices, (list, tuple)):
            indices: list[int] = []
            for index in result_indices:
                try:
                    value = int(index)
                except (TypeError, ValueError):
                    continue
                if 0 <= value < len(frame):
                    indices.append(value)
            return indices
        if issue.row_number is None:
            return []

        mask = pd.Series(True, index=frame.index)
        matched_by_tracking = False
        if "원본 행 번호" in frame.columns:
            mask &= frame["원본 행 번호"].astype(str) == str(issue.row_number)
            matched_by_tracking = True
        if issue.file_name and "원본 파일명" in frame.columns:
            mask &= frame["원본 파일명"].astype(str) == str(issue.file_name)
        if issue.sheet_name and "원본 시트명" in frame.columns:
            mask &= frame["원본 시트명"].astype(str) == str(issue.sheet_name)
        if matched_by_tracking:
            indices = [int(index) for index in frame.index[mask]]
            if indices:
                return indices

        index = int(issue.row_number) - 2
        if 0 <= index < len(frame):
            return [index]
        return []

    def _summary_frame(self, result: JobResult) -> pd.DataFrame:
        rows = []
        for key, value in result.summary.items():
            rows.append({"항목": SUMMARY_LABELS.get(key, key), "값": value})
        if not rows:
            rows.append({"항목": "결과 행 수", "값": len(result.result_frame)})
        return pd.DataFrame(rows)

    def _mark_result_sheet(
        self,
        workbook,
        result: JobResult,
        privacy_records: list[dict[str, object]],
        max_marked_cells: int | None = None,
    ) -> None:
        if SHEET_RESULT not in workbook.sheetnames:
            return
        sheet = workbook[SHEET_RESULT]
        privacy_fill = PatternFill("solid", fgColor="FDE68A")
        remaining_marks = max_marked_cells

        for record in privacy_records:
            if remaining_marks == 0:
                return
            column_index = self._find_column_index(sheet, str(record.get("컬럼명", "")))
            if column_index is None:
                continue
            message = (
                f"개인정보 의심: {record.get('점검 유형', '')}\n"
                f"위험도: {record.get('위험도', '')}\n"
                f"감지 건수: {record.get('감지 건수', '')}\n"
                f"{record.get('조치 안내', '')}"
            )
            remaining_marks = self._mark_column(
                sheet,
                column_index,
                privacy_fill,
                message,
                max_cell_comments=30,
                remaining_marks=remaining_marks,
            )

        for issue in result.issues:
            if remaining_marks == 0:
                return
            if not issue.details.get("mark_cells", True):
                continue
            indices = self._matching_result_indices(result.result_frame, issue)
            columns_to_mark = self._issue_columns_to_mark(issue)
            message = (
                f"확인 필요: {ISSUE_LABELS.get(issue.issue_type, issue.issue_type)}\n"
                f"{issue.message}\n"
                f"조치: {ISSUE_ACTIONS.get(issue.issue_type, '원본 자료와 매핑 설정을 확인하세요.')}"
            )
            if indices:
                for index in indices:
                    excel_row = int(index) + 2
                    issue_fill = self._fill_for_issue(issue)
                    if columns_to_mark:
                        marked = False
                        for column_name in columns_to_mark:
                            if remaining_marks == 0:
                                return
                            column_index = self._find_column_index(sheet, column_name)
                            if column_index is None:
                                continue
                            if self._mark_cell(sheet.cell(row=excel_row, column=column_index), issue_fill, message):
                                remaining_marks = self._decrement_mark_budget(remaining_marks)
                            marked = True
                        if marked:
                            continue
                    if issue.column_name:
                        column_index = self._find_column_index(sheet, issue.column_name)
                        if column_index is not None:
                            if self._mark_cell(sheet.cell(row=excel_row, column=column_index), issue_fill, message):
                                remaining_marks = self._decrement_mark_budget(remaining_marks)
                            continue
                    for cell in sheet[excel_row]:
                        if remaining_marks == 0:
                            return
                        if self._mark_cell(cell, issue_fill, message):
                            remaining_marks = self._decrement_mark_budget(remaining_marks)
                continue
            if issue.column_name:
                column_index = self._find_column_index(sheet, issue.column_name)
                if column_index is not None:
                    remaining_marks = self._mark_column(
                        sheet,
                        column_index,
                        self._fill_for_issue(issue),
                        message,
                        max_cell_comments=10,
                        remaining_marks=remaining_marks,
                    )

    def _fill_for_issue(self, issue) -> PatternFill:
        if issue.severity == "error":
            return PatternFill("solid", fgColor="FCA5A5")
        return PatternFill("solid", fgColor="FDE68A")

    def _issue_columns_to_mark(self, issue) -> list[str]:
        columns: list[str] = []
        if issue.column_name:
            columns.append(str(issue.column_name))
        result_columns = issue.details.get("result_columns") if isinstance(issue.details, dict) else None
        if isinstance(result_columns, (list, tuple)):
            columns.extend(str(column) for column in result_columns if str(column).strip())
        seen: set[str] = set()
        unique_columns: list[str] = []
        for column in columns:
            if column in seen:
                continue
            seen.add(column)
            unique_columns.append(column)
        return unique_columns

    def _issue_column_text(self, issue) -> str | None:
        columns = self._issue_columns_to_mark(issue)
        if not columns:
            return None
        return ", ".join(columns)

    def _privacy_summary_text(self, records: list[dict[str, object]]) -> str:
        if not records:
            return "의심 항목 없음"
        counts: dict[str, int] = {}
        for record in records:
            category = str(record.get("점검 유형", "") or "기타")
            try:
                count = int(record.get("감지 건수", 0) or 0)
            except (TypeError, ValueError):
                count = 0
            counts[category] = counts.get(category, 0) + count
        return ", ".join(f"{category} {count}건" for category, count in counts.items())

    def _mark_column(
        self,
        sheet,
        column_index: int,
        fill: PatternFill,
        message: str,
        max_cell_comments: int,
        remaining_marks: int | None = None,
    ) -> int | None:
        if remaining_marks == 0:
            return remaining_marks
        if self._mark_cell(sheet.cell(row=1, column=column_index), fill, message):
            remaining_marks = self._decrement_mark_budget(remaining_marks)
        comments_left = max_cell_comments
        for row_index in range(2, sheet.max_row + 1):
            if remaining_marks == 0:
                break
            cell = sheet.cell(row=row_index, column=column_index)
            if cell.value in (None, ""):
                continue
            cell.fill = fill
            remaining_marks = self._decrement_mark_budget(remaining_marks)
            if comments_left > 0 and cell.comment is None:
                cell.comment = make_comment(message)
                comments_left -= 1
        return remaining_marks

    def _mark_cell(self, cell, fill: PatternFill, message: str) -> bool:
        cell.fill = fill
        if cell.comment is None:
            cell.comment = make_comment(message)
        return True

    def _decrement_mark_budget(self, remaining_marks: int | None) -> int | None:
        if remaining_marks is None:
            return None
        return max(remaining_marks - 1, 0)

    def _find_column_index(self, sheet, column_name: str) -> int | None:
        for cell in sheet[1]:
            if str(cell.value) == column_name:
                return int(cell.column)
        return None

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
