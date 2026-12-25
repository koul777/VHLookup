from __future__ import annotations

import re
from collections.abc import Callable, Sequence
from dataclasses import dataclass, field
from numbers import Real
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from vhlookup_core.excel_comments import make_comment
from vhlookup_core.excel_output import workbook_writer, write_frame
from vhlookup_core.header import HeaderDetector
from vhlookup_core.loader import ExcelLoader
from vhlookup_core.models import JobResult
from vhlookup_core.normalization import display_value, is_blank, normalize_header, read_number, total_row_mask
from vhlookup_core.sheet import SheetDetector, data_sheets, left_out_issues, left_out_message


SPLIT_COLUMN_HINTS = (
    "부서",
    "기관",
    "학교",
    "소속",
    "팀",
    "과",
    "department",
    "dept",
    "division",
    "office",
    "state",
    "status",
    "position",
    "manager",
)

PIVOT_ROW_HINTS = (
    "부서",
    "기관",
    "학교",
    "소속",
    "팀",
    "과",
    "사업",
    "항목",
    "구분",
    "상태",
    "직급",
    "담당",
    "department",
    "dept",
    "division",
    "office",
    "category",
    "status",
    "type",
)

PIVOT_COLUMN_HINTS = (
    "월",
    "분기",
    "연도",
    "년도",
    "상태",
    "구분",
    "month",
    "quarter",
    "year",
    "status",
    "type",
)

PIVOT_VALUE_HINTS = (
    "금액",
    "예산",
    "수당",
    "단가",
    "급여",
    "지급",
    "집행",
    "수량",
    "인원",
    "현원",
    "정원",
    "건수",
    "점수",
    "salary",
    "amount",
    "budget",
    "pay",
    "cost",
    "price",
    "fee",
    "qty",
    "quantity",
    "count",
    "total",
)

NON_VALUE_HINTS = (
    "사번",
    "직원번호",
    "기관코드",
    "학교코드",
    "코드",
    "id",
    "번호",
    "연락처",
    "전화",
    "우편",
    "phone",
    "tel",
    "code",
)

AGGREGATION_ALIASES = {
    "건수": "건수",
    "count": "건수",
    "행개수": "건수",
    "개수": "건수",
    "합계": "합계",
    "sum": "합계",
    "total": "합계",
    "평균": "평균",
    "average": "평균",
    "mean": "평균",
    "최대": "최대",
    "max": "최대",
    "최소": "최소",
    "min": "최소",
}

AGGREGATION_FUNCTIONS = {
    "건수": "sum",
    "합계": "sum",
    "평균": "mean",
    "최대": "max",
    "최소": "min",
}
# 요약표 마지막 줄의 이름. 평균표의 마지막 줄은 합계가 아니라 전체 평균이다.
PIVOT_TOTAL_LABELS = {"평균": "전체 평균", "최대": "전체 최대", "최소": "전체 최소"}
# 행과 열의 모든 짝에 칸을 만들므로, 신청번호처럼 값이 저마다 다른 열을 둘 고르면 메모리가 바닥난다.
MAX_PIVOT_CELLS = 1_000_000

COUNT_HELPER_COLUMN = "__vhlookup_row_count__"
VALUE_HELPER_COLUMN = "__vhlookup_value__"
COUNT_DISPLAY_COLUMN = "건수"
PIVOT_DECIMAL_PLACES = 2
PIVOT_INTEGER_FORMAT = "#,##0"
PIVOT_DECIMAL_FORMAT = "#,##0.##"
WIDTH_SCAN_ROW_LIMIT = 200
ProgressCallback = Callable[[int, str], None]


@dataclass(frozen=True)
class SplitWorkbookResult:
    output_path: Path
    split_column: str
    sheet_count: int
    row_count: int
    left_out_message: str = ""


@dataclass(frozen=True)
class SheetMergeResult:
    output_path: Path
    sheet_names: tuple[str, ...]
    skipped_sheet_names: tuple[str, ...]
    source_sheet_column: str
    row_count: int
    total_row_count: int = 0


@dataclass(frozen=True)
class PivotSummaryResult:
    source_frame: pd.DataFrame
    pivot_frame: pd.DataFrame
    top_frame: pd.DataFrame
    guide_frame: pd.DataFrame
    invalid_rows: pd.DataFrame
    summary: dict[str, Any]
    total_rows: pd.DataFrame = field(default_factory=pd.DataFrame)


@dataclass(frozen=True)
class PivotWorkbookResult:
    output_path: Path
    row_column: str
    column_column: str | None
    value_column: str | None
    aggregation: str
    row_count: int
    invalid_value_count: int
    total_row_count: int = 0


class AdminWorkbookTools:
    def __init__(
        self,
        loader: ExcelLoader | None = None,
        header_detector: HeaderDetector | None = None,
        sheet_detector: SheetDetector | None = None,
    ) -> None:
        self.loader = loader or ExcelLoader()
        self.header_detector = header_detector or HeaderDetector()
        self.sheet_detector = sheet_detector or SheetDetector(self.header_detector)

    def load_table(self, path: str | Path, max_rows: int | None = None) -> tuple[pd.DataFrame, dict[str, Any]]:
        source = self.loader.load(path, max_rows=max_rows)
        sheet = self.sheet_detector.select(source)
        detection = self.header_detector.detect(sheet)
        table = self.header_detector.apply(sheet, detection)
        metadata = {
            "file_name": Path(path).name,
            "sheet_name": sheet.name,
            "header_row_number": detection.header_row_number,
            "source_rows": self.header_detector.source_rows(sheet, detection),
            "left_out_message": left_out_message(sheet),
            "header_confidence": detection.confidence,
            "warnings": detection.warnings,
        }
        return table, metadata

    def list_sheet_names(self, path: str | Path) -> tuple[str, ...]:
        """Return workbook sheet names in their original order."""
        return tuple(sheet.name for sheet in data_sheets(self.loader.load(path, max_rows=1)))

    def prepare_merged_sheets(
        self,
        path: str | Path,
        sheet_names: Sequence[str] | None = None,
        max_rows: int | None = None,
        include_source_sheet: bool | None = True,
    ) -> tuple[pd.DataFrame, dict[str, Any]]:
        """Stack selected sheets vertically, aligning columns by normalized header."""
        source = self.loader.load(path, max_rows=max_rows)
        available_names = tuple(sheet.name for sheet in source.sheets)
        chosen_names = [sheet.name for sheet in data_sheets(source)] if sheet_names is None else sheet_names
        requested_names = tuple(dict.fromkeys(str(name) for name in chosen_names))
        missing_names = [name for name in requested_names if name not in available_names]
        if missing_names:
            raise KeyError(f"시트를 찾지 못했습니다: {', '.join(missing_names)}")
        if not requested_names:
            raise ValueError("합칠 시트를 하나 이상 선택하세요.")

        requested = set(requested_names)
        prepared: list[tuple[str, pd.DataFrame, dict[str, Any]]] = []
        skipped_names: list[str] = []
        canonical_columns: dict[str, str] = {}
        sheet_details: list[dict[str, Any]] = []

        for sheet in source.sheets:
            if sheet.name not in requested:
                continue
            detection = self.header_detector.detect(sheet)
            table = self.header_detector.apply(sheet, detection)
            cleaned = self._clean_frame(table).reset_index(drop=True)
            cleaned.columns = self._unique_column_names(cleaned.columns)
            if cleaned.empty or len(cleaned.columns) == 0:
                skipped_names.append(sheet.name)
                sheet_details.append(
                    {
                        "sheet_name": sheet.name,
                        "row_count": 0,
                        "column_count": 0,
                        "header_row_number": detection.header_row_number,
                        "header_confidence": detection.confidence,
                        "warnings": tuple(detection.warnings) + ("데이터 행이 없어 제외했습니다.",),
                        "included": False,
                    }
                )
                continue

            rename_map: dict[str, str] = {}
            used_in_sheet: set[str] = set()
            for column in cleaned.columns:
                display_name = str(column)
                normalized = normalize_header(display_name) or display_name.casefold()
                canonical = canonical_columns.setdefault(normalized, display_name)
                if canonical in used_in_sheet:
                    canonical = display_name
                rename_map[display_name] = canonical
                used_in_sheet.add(canonical)
            cleaned = cleaned.rename(columns=rename_map)
            prepared.append((sheet.name, cleaned, {"detection": detection}))
            sheet_details.append(
                {
                    "sheet_name": sheet.name,
                    "row_count": len(cleaned),
                    "column_count": len(cleaned.columns),
                    "header_row_number": detection.header_row_number,
                    "header_confidence": detection.confidence,
                    "warnings": detection.warnings,
                    "included": True,
                    "total_row_count": int(total_row_mask(cleaned).sum()),
                }
            )

        if not prepared:
            raise ValueError("선택한 시트에 합칠 데이터 행이 없습니다.")

        source_sheet_column = self._source_sheet_column_name(frame for _, frame, _ in prepared)
        should_add_source = include_source_sheet is True or (include_source_sheet is None and len(prepared) > 1)
        frames: list[pd.DataFrame] = []
        for sheet_name, frame, _details in prepared:
            current = frame.copy()
            if should_add_source:
                current.insert(0, source_sheet_column, sheet_name)
            frames.append(current)
        merged = pd.concat(frames, ignore_index=True, sort=False)
        merged = self._clean_frame(merged).reset_index(drop=True)

        included_names = tuple(name for name, _frame, _details in prepared)
        metadata = {
            "file_name": Path(path).name,
            "sheet_name": ", ".join(included_names),
            "sheet_names": included_names,
            "sheet_count": len(included_names),
            "requested_sheet_names": requested_names,
            "skipped_sheet_names": tuple(skipped_names),
            "source_sheet_column": source_sheet_column if should_add_source else "",
            "row_count": len(merged),
            "sheet_details": tuple(sheet_details),
        }
        return merged, metadata

    def write_merged_sheets_workbook(
        self,
        path: str | Path,
        output_path: str | Path,
        sheet_names: Sequence[str] | None = None,
        progress_callback: ProgressCallback | None = None,
    ) -> SheetMergeResult:
        self._emit_progress(progress_callback, 10, "원본 시트 읽는 중")
        merged, metadata = self.prepare_merged_sheets(path, sheet_names=sheet_names, include_source_sheet=True)
        if len(merged) > 1_048_575:
            raise ValueError("합친 데이터가 엑셀 한 시트의 최대 행 수(1,048,575개)를 초과합니다.")
        self._emit_progress(progress_callback, 70, f"{metadata['sheet_count']}개 시트 합치는 중")
        output = Path(output_path)
        with workbook_writer(output, (path,)) as writer:
            write_frame(writer, merged, "합친결과")
            write_frame(writer, self._sheet_merge_review_frame(metadata), "확인사항")
            self._emit_progress(progress_callback, 90, "결과 엑셀 서식 적용 중")
            self._style_workbook(writer.book)
        self._emit_progress(progress_callback, 100, "완료")
        return SheetMergeResult(
            output_path=output,
            sheet_names=tuple(metadata["sheet_names"]),
            skipped_sheet_names=tuple(metadata["skipped_sheet_names"]),
            source_sheet_column=str(metadata["source_sheet_column"]),
            row_count=len(merged),
            total_row_count=sum(detail.get("total_row_count", 0) for detail in metadata["sheet_details"]),
        )

    def clean_file(self, path: str | Path) -> JobResult:
        table, metadata = self.load_table(path)
        original_rows = len(table)
        original_columns = len(table.columns)
        cleaned = self._clean_frame(table)
        removed_rows = original_rows - len(cleaned)
        removed_columns = original_columns - len(cleaned.columns)
        duplicate_rows = int(cleaned.duplicated().sum()) if not cleaned.empty else 0
        blank_cells = int(cleaned.map(is_blank).sum().sum()) if not cleaned.empty else 0

        original_row_numbers = [metadata["source_rows"][index] for index in cleaned.index]
        cleaned = cleaned.reset_index(drop=True)
        self._insert_tracking_columns(cleaned, metadata, original_row_numbers)

        summary = {
            "workflow": "엑셀 파일 실무 정리",
            "row_count": len(cleaned),
            "original_row_count": original_rows,
            "original_column_count": original_columns,
            "removed_blank_rows": removed_rows,
            "removed_blank_columns": removed_columns,
            "duplicate_row_count": duplicate_rows,
            "blank_cell_count": blank_cells,
        }
        mapping_records = [
            {
                "역할": "파일 정리",
                "파일명": metadata["file_name"],
                "시트명": metadata["sheet_name"],
                "원본 컬럼": "",
                "표준 컬럼": "",
                "신뢰도": metadata["header_confidence"],
                "추천 방식": f"{metadata['header_row_number']}행을 헤더로 보고 정리본 생성",
                "검토 메모": "빈 행/빈 열 제거, 문자 앞뒤 공백 제거, 필터/틀고정 적용",
            },
            {
                "역할": "정리 요약",
                "파일명": metadata["file_name"],
                "시트명": metadata["sheet_name"],
                "원본 컬럼": "",
                "표준 컬럼": "",
                "신뢰도": 1.0,
                "추천 방식": "원본 파일은 수정하지 않고 새 결과 파일 생성",
                "검토 메모": f"빈 행 {removed_rows}개, 빈 열 {removed_columns}개, 중복 행 {duplicate_rows}개",
            },
        ]
        return JobResult(result_frame=cleaned, issues=left_out_issues(metadata), summary=summary, mapping_records=mapping_records)

    def infer_split_column(self, frame: pd.DataFrame) -> str:
        candidates: list[tuple[int, float, str]] = []
        row_count = max(len(frame), 1)
        for column in frame.columns:
            series = frame[column].dropna().map(lambda value: str(value).strip())
            series = series[series != ""]
            if series.empty:
                continue
            unique_count = int(series.nunique())
            if unique_count < 2 or unique_count > min(60, max(8, row_count // 2)):
                continue
            normalized = normalize_header(column)
            hint_score = 1 if any(hint in normalized for hint in SPLIT_COLUMN_HINTS) else 0
            ratio = unique_count / row_count
            candidates.append((hint_score, -ratio, str(column)))
        if candidates:
            candidates.sort(reverse=True)
            return candidates[0][2]
        for column in frame.columns:
            if frame[column].dropna().nunique() > 1:
                return str(column)
        raise ValueError("분류 기준으로 사용할 만한 열을 찾지 못했습니다.")

    def write_split_workbook(
        self,
        path: str | Path,
        output_path: str | Path,
        split_column: str | None = None,
        progress_callback: ProgressCallback | None = None,
    ) -> SplitWorkbookResult:
        self._emit_progress(progress_callback, 10, "원본 파일 읽는 중")
        table, metadata = self.load_table(path)
        self._emit_progress(progress_callback, 30, "빈 행/열 정리 중")
        cleaned = self._clean_frame(table).reset_index(drop=True)
        selected_column = split_column or self.infer_split_column(cleaned)
        if selected_column not in cleaned.columns:
            raise KeyError(f"분류 기준 열을 찾지 못했습니다: {selected_column}")

        output = Path(output_path)
        groups = list(cleaned.groupby(cleaned[selected_column].map(lambda value: "(빈값)" if is_blank(value) else str(value)), dropna=False))
        used_sheet_names = {"전체", "확인사항"}
        split_sheet_names: list[str] = []
        self._emit_progress(progress_callback, 45, f"{len(groups)}개 분류 시트 생성 중")
        with workbook_writer(output, (path,)) as writer:
            group_count = max(len(groups), 1)
            for group_index, (value, group) in enumerate(groups, start=1):
                sheet_name = self._unique_sheet_name(value, used_sheet_names)
                write_frame(writer, group, sheet_name)
                split_sheet_names.append(sheet_name)
                self._emit_progress(
                    progress_callback,
                    45 + int(group_index / group_count * 35),
                    f"{group_index}/{len(groups)} 분류 시트 저장 중",
                )
            write_frame(writer, cleaned, "전체")
            guide = pd.DataFrame(
                [
                    {"항목": "먼저 볼 내용", "내용": "앞쪽의 분류별 시트에서 나뉜 결과를 바로 확인하세요."},
                    {"항목": "원본 파일", "내용": metadata["file_name"]},
                    {"항목": "원본 시트", "내용": metadata["sheet_name"]},
                    {"항목": "넣지 않은 시트", "내용": metadata["left_out_message"] or "없음"},
                    {"항목": "분류 기준 열", "내용": selected_column},
                    {"항목": "전체 행 수", "내용": len(cleaned)},
                    {"항목": "생성 시트 수", "내용": len(groups)},
                    {"항목": "주의", "내용": "원본 파일은 수정하지 않았습니다."},
                ]
            )
            write_frame(writer, guide, "확인사항")
            self._emit_progress(progress_callback, 90, "결과 엑셀 서식 적용 중")
            self._style_workbook(writer.book)
        self._emit_progress(progress_callback, 100, "완료")
        return SplitWorkbookResult(output, selected_column, len(groups), len(cleaned), metadata["left_out_message"])

    def prepare_pivot_source(
        self,
        path: str | Path,
        max_rows: int | None = None,
        sheet_names: Sequence[str] | None = None,
    ) -> tuple[pd.DataFrame, dict[str, Any]]:
        return self.prepare_merged_sheets(
            path,
            sheet_names=sheet_names,
            max_rows=max_rows,
            include_source_sheet=None,
        )

    def infer_pivot_defaults(self, frame: pd.DataFrame) -> dict[str, str]:
        cleaned = frame.copy()
        cleaned.columns = self._unique_column_names(cleaned.columns)
        row_column = self._infer_pivot_row_column(cleaned)
        value_column = self._infer_pivot_value_column(cleaned)
        column_column = self._infer_pivot_column_column(cleaned, row_column, value_column)
        return {
            "row_column": row_column,
            "column_column": column_column,
            "value_column": value_column,
            "aggregation": "합계" if value_column else "건수",
        }

    def build_pivot_summary(
        self,
        frame: pd.DataFrame,
        row_column: str,
        column_column: str | None = None,
        value_column: str | None = None,
        aggregation: str = "건수",
        metadata: dict[str, Any] | None = None,
    ) -> PivotSummaryResult:
        source = self._clean_frame(frame).reset_index(drop=True)
        source.columns = self._unique_column_names(source.columns)
        if not row_column:
            raise ValueError("행 기준 열을 선택하세요.")
        if row_column not in source.columns:
            raise KeyError(f"행 기준 열을 찾지 못했습니다: {row_column}")

        selected_column = self._none_if_empty(column_column)
        selected_value = self._none_if_empty(value_column)
        aggregation_label = self._normalize_aggregation(aggregation)
        if selected_column == row_column:
            raise ValueError("열 기준은 행 기준과 다른 열을 선택하세요.")
        if selected_column and selected_column not in source.columns:
            raise KeyError(f"열 기준 열을 찾지 못했습니다: {selected_column}")

        is_total = total_row_mask(source)  # 함께 더하면 합이 두 번 들어간다
        total_rows = source.loc[is_total]
        work = source.loc[~is_total].copy()
        invalid_rows = pd.DataFrame()
        if aggregation_label == "건수":
            work[COUNT_HELPER_COLUMN] = 1
            values_column = COUNT_HELPER_COLUMN
            output_value_column = COUNT_DISPLAY_COLUMN
        else:
            if not selected_value:
                raise ValueError("합계/평균/최대/최소를 만들려면 값 열을 선택하세요.")
            if selected_value not in source.columns:
                raise KeyError(f"값 열을 찾지 못했습니다: {selected_value}")
            numeric_values = self._coerce_numeric(work[selected_value])
            blank_mask = work[selected_value].map(is_blank)
            invalid_mask = ~blank_mask & numeric_values.isna()
            if invalid_mask.any():
                invalid_rows = work.loc[invalid_mask].copy()
                reasons = [self._number_error(selected_value, value) for value in invalid_rows[selected_value]]
                invalid_rows.insert(0, "오류내용", reasons, allow_duplicates=True)
            work = work.loc[~invalid_mask].copy()
            # 행 기준이나 열 기준과 같은 열을 고르면 아래에서 글자로 바뀌므로 값은 따로 둔다.
            values_column = VALUE_HELPER_COLUMN
            work[values_column] = numeric_values.loc[~invalid_mask]
            output_value_column = f"{selected_value}_{aggregation_label}"

        work[row_column] = work[row_column].map(self._pivot_label)
        if selected_column:
            work[selected_column] = work[selected_column].map(self._pivot_label)
            column_count = work[selected_column].nunique()
            if column_count * work[row_column].nunique() > MAX_PIVOT_CELLS:
                raise ValueError(
                    f"열 기준 '{selected_column}'에 서로 다른 값이 {column_count:,}개라 표가 너무 커집니다. "
                    "부서나 직급처럼 값의 종류가 적은 열을 선택하세요."
                )

        pivot_frame = self._make_pivot_frame(
            work,
            row_column=row_column,
            column_column=selected_column,
            values_column=values_column,
            output_value_column=output_value_column,
            aggregation=aggregation_label,
        )
        pivot_frame = self._clean_pivot_display_numbers(pivot_frame, label_columns={row_column})
        total_label = PIVOT_TOTAL_LABELS.get(aggregation_label, "합계")
        top_frame = self._make_top_frame(pivot_frame, row_column, selected_column, output_value_column, total_label)
        top_frame = self._clean_pivot_display_numbers(top_frame, label_columns={"순위", row_column})
        guide_frame = self._pivot_guide_frame(
            metadata=metadata,
            row_column=row_column,
            column_column=selected_column,
            value_column=None if aggregation_label == "건수" else selected_value,
            aggregation=aggregation_label,
            source_rows=len(source),
            invalid_rows=len(invalid_rows),
            total_rows=len(total_rows),
        )
        summary = {
            "workflow": "피벗 요약표 만들기",
            "source_sheet_count": int((metadata or {}).get("sheet_count", 1)),
            "source_sheet_names": ", ".join((metadata or {}).get("sheet_names", ())) or (metadata or {}).get("sheet_name", ""),
            "row_column": row_column,
            "column_column": selected_column or "",
            "value_column": selected_value or COUNT_DISPLAY_COLUMN,
            "aggregation": aggregation_label,
            "row_count": len(source),
            "summary_row_count": len(pivot_frame),
            "invalid_value_count": len(invalid_rows),
        }
        return PivotSummaryResult(source, pivot_frame, top_frame, guide_frame, invalid_rows, summary, total_rows)

    def write_pivot_workbook(
        self,
        path: str | Path,
        output_path: str | Path,
        row_column: str,
        column_column: str | None = None,
        value_column: str | None = None,
        aggregation: str = "건수",
        progress_callback: ProgressCallback | None = None,
        sheet_names: Sequence[str] | None = None,
    ) -> PivotWorkbookResult:
        self._emit_progress(progress_callback, 10, "원본 시트 읽는 중")
        source, metadata = self.prepare_pivot_source(path, sheet_names=sheet_names)
        self._emit_progress(progress_callback, 45, "피벗 집계 계산 중")
        result = self.build_pivot_summary(
            source,
            row_column=row_column,
            column_column=column_column,
            value_column=value_column,
            aggregation=aggregation,
            metadata=metadata,
        )
        output = Path(output_path)
        self._emit_progress(progress_callback, 80, "피벗 결과 엑셀 저장 중")
        with workbook_writer(output, (path,)) as writer:
            write_frame(writer, result.pivot_frame, "피벗요약")
            write_frame(writer, self._pivot_review_frame(result), "확인사항")
            self._style_workbook(writer.book)
            self._format_pivot_number_cells(writer.book, result)
            self._mark_pivot_summary(writer.book, result)
        self._emit_progress(progress_callback, 100, "완료")
        return PivotWorkbookResult(
            output_path=output,
            row_column=str(result.summary["row_column"]),
            column_column=str(result.summary["column_column"]) or None,
            value_column=str(result.summary["value_column"]) or None,
            aggregation=str(result.summary["aggregation"]),
            row_count=int(result.summary["row_count"]),
            invalid_value_count=int(result.summary["invalid_value_count"]),
            total_row_count=len(result.total_rows),
        )

    def _emit_progress(self, callback: ProgressCallback | None, percent: int, message: str) -> None:
        if callback is None:
            return
        callback(max(0, min(int(percent), 100)), message)

    def _pivot_review_frame(self, result: PivotSummaryResult) -> pd.DataFrame:
        rows: list[dict[str, object]] = []
        columns = ["구분", "기준/컬럼", "내용", "확인할 점"]

        for _, total_row in result.total_rows.head(50).iterrows():
            rows.append(
                {
                    "구분": "뺀 합계 행",
                    "기준/컬럼": "",
                    "내용": "; ".join(f"{column}={value}" for column, value in total_row.items() if not is_blank(value)),
                    "확인할 점": "원본에 있던 합계 행입니다. 두 번 더해지지 않게 뺐으니 요약표의 합계와 맞는지 확인하세요.",
                }
            )

        for _, invalid_row in result.invalid_rows.head(50).iterrows():
            rows.append(
                {
                    "구분": "숫자 오류",
                    "기준/컬럼": result.summary.get("value_column", ""),
                    "내용": "; ".join(f"{column}={value}" for column, value in invalid_row.items()),
                    "확인할 점": "이 행은 빼고 계산했습니다. 원본의 값을 고친 뒤 다시 만드세요.",
                }
            )

        for _, guide_row in result.guide_frame.iterrows():
            rows.append(
                {
                    "구분": "요약 기준",
                    "기준/컬럼": guide_row.get("항목", ""),
                    "내용": guide_row.get("내용", ""),
                    "확인할 점": "",
                }
            )

        for _, top_row in result.top_frame.head(20).iterrows():
            label = top_row.get(result.summary.get("row_column", ""), "")
            rows.append(
                {
                    "구분": "상위 목록",
                    "기준/컬럼": label,
                    "내용": "; ".join(f"{column}={value}" for column, value in top_row.items()),
                    "확인할 점": "상위 항목이 예상과 맞는지 확인하세요.",
                }
            )

        for key, value in result.summary.items():
            rows.append(
                {
                    "구분": "처리 요약",
                    "기준/컬럼": key,
                    "내용": value,
                    "확인할 점": "",
                }
            )

        if not rows:
            rows.append({"구분": "확인", "기준/컬럼": "", "내용": "추가 확인 항목이 없습니다.", "확인할 점": "첫 시트를 확인하세요."})
        return pd.DataFrame(rows, columns=columns)

    def _number_error(self, column: str, value: object) -> str:
        text = display_value(value)
        # (100)은 음수로도, '그중 100'으로도 쓰여 짐작하지 않는다.
        hint = " 음수면 -100처럼 적으세요." if re.fullmatch(r"\([\d,.]+\)|[▲▼]\s*[\d,.]+", text) else ""
        return f"{column} 열의 '{text}' 값을 숫자로 읽을 수 없습니다.{hint}"

    def _clean_frame(self, frame: pd.DataFrame) -> pd.DataFrame:
        cleaned = frame.copy()
        cleaned = cleaned.dropna(axis=0, how="all").dropna(axis=1, how="all")
        for column in cleaned.columns:
            if pd.api.types.is_object_dtype(cleaned[column]) or pd.api.types.is_string_dtype(cleaned[column]):
                cleaned[column] = cleaned[column].map(lambda value: value.strip() if isinstance(value, str) else value)
        return cleaned

    def _source_sheet_column_name(self, frames) -> str:
        existing = {str(column) for frame in frames for column in frame.columns}
        base = "원본 시트명"
        if base not in existing:
            return base
        base = "처리 원본 시트명"
        name = base
        suffix = 2
        while name in existing:
            name = f"{base}_{suffix}"
            suffix += 1
        return name

    def _sheet_merge_review_frame(self, metadata: dict[str, Any]) -> pd.DataFrame:
        rows: list[dict[str, object]] = [
            {
                "구분": "처리 요약",
                "시트명": "",
                "행 수": metadata.get("row_count", 0),
                "열 수": "",
                "내용": f"{metadata.get('sheet_count', 0)}개 시트를 세로로 합쳤습니다.",
            },
            {
                "구분": "원본 파일",
                "시트명": "",
                "행 수": "",
                "열 수": "",
                "내용": metadata.get("file_name", ""),
            },
            {
                "구분": "추적 컬럼",
                "시트명": "",
                "행 수": "",
                "열 수": "",
                "내용": f"{metadata.get('source_sheet_column', '원본 시트명')} 열에서 각 행의 원본 시트를 확인할 수 있습니다.",
            },
        ]
        for detail in metadata.get("sheet_details", ()):
            warnings = list(detail.get("warnings", ()))
            if detail.get("total_row_count"):
                warnings.append(f"합계 줄 {detail['total_row_count']}개가 들어 있습니다. 합친 표에서 다시 더할 때는 빼세요.")
            content = "; ".join(str(warning) for warning in warnings) if warnings else "정상 처리"
            rows.append(
                {
                    "구분": "시트별 처리" if detail.get("included") else "제외 시트",
                    "시트명": detail.get("sheet_name", ""),
                    "행 수": detail.get("row_count", 0),
                    "열 수": detail.get("column_count", 0),
                    "내용": content,
                }
            )
        rows.append(
            {
                "구분": "주의",
                "시트명": "",
                "행 수": "",
                "열 수": "",
                "내용": "시트마다 없는 컬럼은 빈칸으로 남겼으며 원본 파일은 수정하지 않았습니다.",
            }
        )
        return pd.DataFrame(rows, columns=["구분", "시트명", "행 수", "열 수", "내용"])

    def _unique_column_names(self, columns) -> list[str]:
        bases = [str(column).strip() or "빈열" for column in columns]
        taken = set(bases)
        used: dict[str, int] = {}
        names: list[str] = []
        for base in bases:
            used[base] = used.get(base, 0) + 1
            name = base
            if used[base] > 1:
                while (name := f"{base}_{used[base]}") in taken:
                    used[base] += 1
            taken.add(name)
            names.append(name)
        return names

    def _infer_pivot_row_column(self, frame: pd.DataFrame) -> str:
        candidates: list[tuple[int, float, str]] = []
        row_count = max(len(frame), 1)
        for column in frame.columns:
            series = frame[column].dropna().map(lambda value: str(value).strip())
            series = series[series != ""]
            if series.empty:
                continue
            unique_count = int(series.nunique())
            if unique_count < 1 or unique_count > min(80, max(8, int(row_count * 0.8))):
                continue
            normalized = normalize_header(column)
            hint_score = self._hint_score(normalized, PIVOT_ROW_HINTS)
            id_penalty = self._hint_score(normalized, NON_VALUE_HINTS)
            ratio = unique_count / row_count
            candidates.append((hint_score - id_penalty, -ratio, str(column)))
        if candidates:
            candidates.sort(reverse=True)
            return candidates[0][2]
        if len(frame.columns) > 0:
            return str(frame.columns[0])
        raise ValueError("피벗 기준으로 사용할 열을 찾지 못했습니다.")

    def _infer_pivot_column_column(
        self,
        frame: pd.DataFrame,
        row_column: str,
        value_column: str,
    ) -> str:
        candidates: list[tuple[int, float, str]] = []
        row_count = max(len(frame), 1)
        for column in frame.columns:
            if str(column) in {row_column, value_column}:
                continue
            series = frame[column].dropna().map(lambda value: str(value).strip())
            series = series[series != ""]
            if series.empty:
                continue
            unique_count = int(series.nunique())
            if unique_count < 2 or unique_count > min(24, max(6, row_count // 2)):
                continue
            normalized = normalize_header(column)
            hint_score = self._hint_score(normalized, PIVOT_COLUMN_HINTS)
            if hint_score <= 0:
                continue
            candidates.append((hint_score, -unique_count / row_count, str(column)))
        if candidates:
            candidates.sort(reverse=True)
            return candidates[0][2]
        return ""

    def _infer_pivot_value_column(self, frame: pd.DataFrame) -> str:
        candidates: list[tuple[int, float, str]] = []
        for column in frame.columns:
            normalized = normalize_header(column)
            non_blank = frame[column][~frame[column].map(is_blank)]
            if non_blank.empty:
                continue
            numeric = self._coerce_numeric(non_blank)
            numeric_ratio = float(numeric.notna().sum()) / max(len(non_blank), 1)
            if numeric_ratio < 0.75:
                continue
            hint_score = self._hint_score(normalized, PIVOT_VALUE_HINTS)
            id_penalty = self._hint_score(normalized, NON_VALUE_HINTS)
            candidates.append((hint_score - id_penalty, numeric_ratio, str(column)))
        if candidates:
            candidates.sort(reverse=True)
            if candidates[0][0] >= 0:
                return candidates[0][2]
        return ""

    def _hint_score(self, normalized_column: str, hints: tuple[str, ...]) -> int:
        for index, hint in enumerate(hints):
            if hint in normalized_column:
                return len(hints) - index
        return 0

    def _coerce_numeric(self, series: pd.Series) -> pd.Series:
        return pd.to_numeric(series.map(read_number), errors="coerce")

    def _normalize_aggregation(self, aggregation: str) -> str:
        key = normalize_header(aggregation)
        if key in AGGREGATION_ALIASES:
            return AGGREGATION_ALIASES[key]
        raise ValueError(f"지원하지 않는 집계 방식입니다: {aggregation}")

    def _none_if_empty(self, value: str | None) -> str | None:
        if value is None:
            return None
        stripped = str(value).strip()
        if not stripped or stripped in {"(선택 안 함)", "(행 개수)"}:
            return None
        return stripped

    def _pivot_label(self, value: object) -> str:
        if is_blank(value):
            return "(빈값)"
        label = str(value).strip()
        # 요약표가 붙이는 마지막 줄과 이름이 겹치면 pandas가 멈춘다.
        return f"{label}(원본)" if label == "합계" or label in PIVOT_TOTAL_LABELS.values() else label

    def _make_pivot_frame(
        self,
        work: pd.DataFrame,
        row_column: str,
        column_column: str | None,
        values_column: str,
        output_value_column: str,
        aggregation: str,
    ) -> pd.DataFrame:
        if work.empty:
            return pd.DataFrame([{"안내": "요약할 데이터가 없습니다."}])
        aggfunc = AGGREGATION_FUNCTIONS[aggregation]
        total_label = PIVOT_TOTAL_LABELS.get(aggregation, "합계")
        if column_column:
            pivot = pd.pivot_table(
                work,
                index=row_column,
                columns=column_column,
                values=values_column,
                aggfunc=aggfunc,
                fill_value=0,
                margins=True,
                margins_name=total_label,
                dropna=False,
            ).reset_index()
            pivot.columns = [str(column) for column in pivot.columns]
            if total_label in pivot.columns:
                total_rows = pivot[pivot[row_column] == total_label]
                body = pivot[pivot[row_column] != total_label].copy()
                body = body.sort_values(total_label, ascending=False, kind="stable")
                pivot = pd.concat([body, total_rows], ignore_index=True)
            return pivot

        grouped = work.groupby(row_column, dropna=False)[values_column].agg(aggfunc).reset_index(name=output_value_column)
        grouped = grouped.sort_values(output_value_column, ascending=False, kind="stable")
        total_value = work[values_column].agg(aggfunc)
        total = pd.DataFrame([{row_column: total_label, output_value_column: total_value}])
        return pd.concat([grouped, total], ignore_index=True)

    def _clean_pivot_display_numbers(self, frame: pd.DataFrame, label_columns: set[str]) -> pd.DataFrame:
        if frame.empty:
            return frame
        output = frame.copy()
        for column in output.columns:
            if str(column) in label_columns:
                continue
            output[column] = output[column].map(self._clean_pivot_number)
        return output

    def _clean_pivot_number(self, value: object) -> object:
        if is_blank(value):
            return value
        if isinstance(value, Real) and not isinstance(value, bool):
            rounded = round(float(value), PIVOT_DECIMAL_PLACES)
            if rounded.is_integer():
                return int(rounded)
            return rounded
        return value

    def _make_top_frame(
        self,
        pivot_frame: pd.DataFrame,
        row_column: str,
        column_column: str | None,
        output_value_column: str,
        total_label: str,
    ) -> pd.DataFrame:
        if pivot_frame.empty or row_column not in pivot_frame.columns:
            return pd.DataFrame([{"안내": "상위목록을 만들 데이터가 없습니다."}])
        body = pivot_frame[pivot_frame[row_column] != total_label].copy()
        if body.empty:
            return pd.DataFrame([{"안내": "상위목록을 만들 데이터가 없습니다."}])
        measure_column = total_label if column_column and total_label in body.columns else output_value_column
        if measure_column not in body.columns:
            measure_column = next((column for column in body.columns if column != row_column), row_column)
        body = body.sort_values(measure_column, ascending=False, kind="stable").head(30).reset_index(drop=True)
        rank = "순위"
        while rank in body.columns:  # 평가 명단에는 '순위' 열이 이미 있다.
            rank = f"요약 {rank}"
        body.insert(0, rank, range(1, len(body) + 1))
        return body

    def _pivot_guide_frame(
        self,
        metadata: dict[str, Any] | None,
        row_column: str,
        column_column: str | None,
        value_column: str | None,
        aggregation: str,
        source_rows: int,
        invalid_rows: int,
        total_rows: int = 0,
    ) -> pd.DataFrame:
        metadata = metadata or {}
        rows = [
            {"항목": "원본 파일", "내용": metadata.get("file_name", "")},
            {"항목": "원본 시트", "내용": metadata.get("sheet_name", "")},
            {"항목": "행 기준", "내용": row_column},
            {"항목": "열 기준", "내용": column_column or "사용 안 함"},
            {"항목": "값 열", "내용": value_column or COUNT_DISPLAY_COLUMN},
            {"항목": "집계 방식", "내용": aggregation},
            {"항목": "원본 행 수", "내용": source_rows},
            {"항목": "뺀 합계 행", "내용": total_rows},
            {"항목": "숫자 오류 행", "내용": invalid_rows},
            {"항목": "주의", "내용": "원본 파일은 수정하지 않았습니다. 이 파일은 실행 시점의 요약표입니다."},
        ]
        return pd.DataFrame(rows)

    def _pivot_check_frame(self, result: PivotSummaryResult) -> pd.DataFrame:
        invalid_count = int(result.summary.get("invalid_value_count", 0))
        base_rows = [
            {
                "먼저 볼 내용": "피벗 요약표",
                "현재 결과": f"{result.summary.get('summary_row_count', 0)}행",
                "바로 할 일": "첫 번째 `피벗요약` 시트에서 요약 결과를 확인하세요.",
                "관련 시트": "피벗요약",
            },
            {
                "먼저 볼 내용": "요약 기준",
                "현재 결과": (
                    f"행 기준: {result.summary.get('row_column', '')}, "
                    f"열 기준: {result.summary.get('column_column', '') or '사용 안 함'}, "
                    f"값: {result.summary.get('value_column', '')}, "
                    f"집계: {result.summary.get('aggregation', '')}"
                ),
                "바로 할 일": "기준이 의도와 다르면 프로그램에서 드롭박스를 다시 선택해 실행하세요.",
                "관련 시트": "기준설명",
            },
        ]
        if invalid_count:
            base_rows.append(
                {
                    "먼저 볼 내용": "숫자 오류 행",
                    "현재 결과": f"{invalid_count}건",
                    "바로 할 일": "`오류행만` 시트에서 숫자로 읽히지 않은 값을 확인하세요.",
                    "관련 시트": "오류행만",
                }
            )
        return pd.DataFrame(base_rows)

    def _mark_pivot_summary(self, workbook, result: PivotSummaryResult) -> None:
        if "피벗요약" not in workbook.sheetnames:
            return
        sheet = workbook["피벗요약"]
        fill = PatternFill("solid", fgColor="DBEAFE")
        message = (
            f"피벗 요약 기준\n"
            f"행 기준: {result.summary.get('row_column', '')}\n"
            f"열 기준: {result.summary.get('column_column', '') or '사용 안 함'}\n"
            f"값: {result.summary.get('value_column', '')}\n"
            f"집계: {result.summary.get('aggregation', '')}"
        )
        for cell in sheet[1]:
            cell.fill = fill
            if cell.comment is None:
                cell.comment = make_comment(message)

    def _format_pivot_number_cells(self, workbook, result: PivotSummaryResult) -> None:
        for sheet_name in ("피벗요약", "상위목록"):
            if sheet_name not in workbook.sheetnames:
                continue
            sheet = workbook[sheet_name]
            for row in sheet.iter_rows(min_row=2):
                for cell in row:
                    if isinstance(cell.value, int):
                        cell.number_format = PIVOT_INTEGER_FORMAT
                    elif isinstance(cell.value, float):
                        cell.number_format = PIVOT_DECIMAL_FORMAT

    def _unique_sheet_name(self, value: object, used_sheet_names: set[str]) -> str:
        raw = re.sub(r"[\[\]\:\*\?\/\\]", "_", str(value)).strip() or "빈값"
        base = raw[:31] or "분류"
        sheet_name = base
        suffix = 2
        while sheet_name in used_sheet_names:
            suffix_text = f"_{suffix}"
            sheet_name = f"{base[:31 - len(suffix_text)]}{suffix_text}"
            suffix += 1
        used_sheet_names.add(sheet_name)
        return sheet_name

    def _insert_tracking_columns(
        self,
        frame: pd.DataFrame,
        metadata: dict[str, Any],
        original_row_numbers: list[int],
    ) -> None:
        columns = set(map(str, frame.columns))
        names = ("원본 파일명", "원본 시트명", "원본 행 번호")
        times = 1
        while columns & set(names):  # 정리한 파일을 거듭 정리하면 앞의 이름이 이미 있다.
            mark = "처리" if times == 1 else f"처리{times}"
            names = (f"{mark} 원본 파일명", f"{mark} 원본 시트명", f"{mark} 원본 행 번호")
            times += 1
        frame.insert(0, names[2], original_row_numbers)
        frame.insert(0, names[1], metadata["sheet_name"])
        frame.insert(0, names[0], metadata["file_name"])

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
