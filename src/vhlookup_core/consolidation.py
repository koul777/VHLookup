from __future__ import annotations

from collections.abc import Callable
from dataclasses import replace
from pathlib import Path
from typing import Literal

import pandas as pd

from vhlookup_core.auto import AutoLookupPlanner
from vhlookup_core.header import HeaderDetector
from vhlookup_core.keys import build_key_series, counts_rows, pair_keys, zero_variants
from vhlookup_core.loader import ExcelLoader, FileReadError, data_files, failed_file_issue, file_labels
from vhlookup_core.mapper import ColumnMapper
from vhlookup_core.merge import MergeEngine
from vhlookup_core.models import JobResult, KeySpec, SheetData, ValidationIssue
from vhlookup_core.normalization import (
    display_value,
    is_blank,
    looks_like_numeric_id_mismatch,
    normalize_header,
    normalize_key_value,
    only_notation_differs,
    sort_ranks,
    total_row_mask,
)
from vhlookup_core.sheet import SheetDetector, left_out_issues, left_out_message
from vhlookup_core.templates import WorkflowTemplate, get_template
from vhlookup_core.validation import SOURCE_FILE, SOURCE_ROW, SOURCE_SHEET, ValidationEngine, ValidationProfile


ProgressCallback = Callable[[int, str], None]
Place = tuple[str, str, int]  # 파일, 시트, 원본 엑셀의 행
VALUE_DIFFERENCE_LIMIT = 300  # 열마다 확인사항에 한 줄씩 적는 수. 나머지는 한 줄로 묶는다.
EXAMPLE_LIMIT = 5


class ConsolidationEngine:
    supported_suffixes = {".xlsx", ".xlsm", ".csv"}

    def __init__(
        self,
        loader: ExcelLoader | None = None,
        sheet_detector: SheetDetector | None = None,
        header_detector: HeaderDetector | None = None,
        mapper: ColumnMapper | None = None,
        validation_engine: ValidationEngine | None = None,
    ) -> None:
        self.loader = loader or ExcelLoader()
        self.header_detector = header_detector or HeaderDetector()
        self.sheet_detector = sheet_detector or SheetDetector(self.header_detector)
        self.mapper = mapper or ColumnMapper()
        self.validation_engine = validation_engine or ValidationEngine()

    def recommend_merge_mode(
        self,
        files: list[str | Path],
        scan_rows: int | str = 30,
        max_rows_per_file: int | None = None,
        progress_callback: ProgressCallback | None = None,
    ) -> Literal["rows", "columns"]:
        loaded: list[pd.DataFrame] = []
        total_files = max(len(files), 1)
        for file_index, file in enumerate(files, start=1):
            try:
                path = Path(file)
                self._emit_progress(
                    progress_callback,
                    5 + int((file_index - 1) / total_files * 55),
                    f"{file_index}/{len(files)} 파일 구조 확인 중: {path.name}",
                )
                source = self.loader.load(path, max_rows=max_rows_per_file)
                sheet = self.sheet_detector.select(source)
                detection = self.header_detector.detect(sheet, scan_rows=scan_rows)
                loaded.append(self.header_detector.apply(sheet, detection))
                self._emit_progress(
                    progress_callback,
                    5 + int(file_index / total_files * 55),
                    f"{file_index}/{len(files)} 파일 구조 확인 완료: {path.name}",
                )
            except Exception:
                self._emit_progress(progress_callback, 100, "합치기 방향을 행 합치기로 선택했습니다.")
                return "rows"
        if len(loaded) < 2:
            self._emit_progress(progress_callback, 100, "합치기 방향을 행 합치기로 선택했습니다.")
            return "rows"

        base = loaded[0]
        planner = AutoLookupPlanner(mapper=self.mapper)
        column_like_count = 0
        self._emit_progress(progress_callback, 65, "행/열 합치기 방향 판단 중")
        for table in loaded[1:]:
            schema_mapping = self.mapper.map_columns(list(table.columns), list(base.columns), threshold=0.70)
            schema_ratio = len(schema_mapping.source_to_target) / max(len(table.columns), len(base.columns), 1)
            if schema_ratio >= 0.70:
                self._emit_progress(progress_callback, 100, "합치기 방향을 행 합치기로 선택했습니다.")
                return "rows"
            try:
                plan = planner.infer_lookup_plan(table, base)
            except Exception:
                self._emit_progress(progress_callback, 100, "합치기 방향을 행 합치기로 선택했습니다.")
                return "rows"
            if plan.confidence < 0.55 or not plan.value_columns:
                self._emit_progress(progress_callback, 100, "합치기 방향을 행 합치기로 선택했습니다.")
                return "rows"
            column_like_count += 1

        mode = "columns" if column_like_count == len(loaded) - 1 else "rows"
        self._emit_progress(
            progress_callback,
            100,
            "합치기 방향을 열 합치기로 선택했습니다." if mode == "columns" else "합치기 방향을 행 합치기로 선택했습니다.",
        )
        return mode

    def consolidate_folder(
        self,
        folder: str | Path,
        standard_columns: list[str] | None = None,
        scan_rows: int | str = 30,
        template: WorkflowTemplate | str | None = None,
        progress_callback: ProgressCallback | None = None,
    ) -> JobResult:
        return self.consolidate_files(
            data_files(folder, self.supported_suffixes),
            standard_columns=standard_columns,
            scan_rows=scan_rows,
            template=template,
            progress_callback=progress_callback,
        )

    def consolidate_files(
        self,
        files: list[str | Path],
        standard_columns: list[str] | None = None,
        scan_rows: int | str = 30,
        template: WorkflowTemplate | str | None = None,
        saved_mappings_by_file: dict[str, dict[str, str]] | None = None,
        max_rows_per_file: int | None = None,
        sort_key_columns: list[str] | None = None,
        progress_callback: ProgressCallback | None = None,
    ) -> JobResult:
        issues: list[ValidationIssue] = []
        frames: list[pd.DataFrame] = []
        mapping_records: list[dict[str, object]] = []
        produced_columns_by_file: dict[str, set[str]] = {}
        sheet_by_file: dict[str, str] = {}
        workflow_template = get_template(template) if isinstance(template, str) else template
        validation_profile = ValidationProfile.from_template(workflow_template)
        if standard_columns is None and workflow_template is not None and workflow_template.standard_columns:
            standard_columns = list(workflow_template.standard_columns)
        resolved_standard_columns = standard_columns
        mapping_count = 0
        used_sheets: list[str] = []

        labels = file_labels(files)
        total_files = max(len(files), 1)
        for file_index, file in enumerate(files, start=1):
            path = Path(file)
            file_name = labels[path]
            try:
                self._emit_progress(
                    progress_callback,
                    5 + int((file_index - 1) / total_files * 65),
                    f"{file_index}/{len(files)} 파일 읽는 중: {file_name}",
                )
                source = self.loader.load(path, max_rows=max_rows_per_file)
                sheet = self.sheet_detector.select(source, prefer=used_sheets)
                used_sheets.append(sheet.name)
                issues.extend(self._left_out_sheet_issues(sheet, file_name))
                detection = self.header_detector.detect(sheet, scan_rows=scan_rows)
                table = self.header_detector.apply(sheet, detection)
                if resolved_standard_columns is None:
                    resolved_standard_columns = list(table.columns)
                saved_mappings = self._mapping_for_file(saved_mappings_by_file, path)
                mapping = self.mapper.map_columns(
                    list(table.columns),
                    resolved_standard_columns,
                    saved_mappings=saved_mappings,
                )
                mapping_count += len(mapping.source_to_target)
                mapping_records.append(
                    {
                        "역할": "헤더 자동탐지",
                        "파일명": file_name,
                        "시트명": sheet.name,
                        "원본 컬럼": "",
                        "표준 컬럼": "",
                        "신뢰도": detection.confidence,
                        "추천 방식": f"{detection.header_row_number}행을 헤더로 자동 선택",
                        "검토 메모": "; ".join(detection.warnings),
                    }
                )
                for source_column, target_column in mapping.source_to_target.items():
                    mapping_records.append(
                        {
                            "역할": "컬럼 매칭",
                            "파일명": file_name,
                            "시트명": sheet.name,
                            "원본 컬럼": source_column,
                            "표준 컬럼": target_column,
                            "신뢰도": mapping.confidence_by_target.get(target_column),
                            "추천 방식": "컬럼명 동의어/유사도",
                            "검토 메모": "",
                        }
                    )
                renamed = table.rename(columns=mapping.source_to_target)
                output = pd.DataFrame(index=table.index)
                produced_columns: set[str] = set()
                for column in resolved_standard_columns:
                    if column in renamed.columns:
                        output[column] = renamed[column]
                        produced_columns.add(str(column))
                    else:
                        output[column] = pd.NA
                preserved_columns = self._append_unmapped_source_columns(
                    output,
                    table,
                    mapped_sources=set(mapping.source_to_target),
                )
                produced_columns.update(str(output_column) for _source_column, output_column in preserved_columns)
                for source_column, output_column in preserved_columns:
                    mapping_records.append(
                        {
                            "역할": "원본 컬럼 보존",
                            "파일명": file_name,
                            "시트명": sheet.name,
                            "원본 컬럼": source_column,
                            "표준 컬럼": output_column,
                            "신뢰도": 1.0,
                            "추천 방식": "표준 컬럼에 매칭되지 않은 열은 삭제하지 않고 결과 뒤쪽에 보존",
                            "검토 메모": "",
                        }
                    )
                output.insert(0, SOURCE_ROW, self.header_detector.source_rows(sheet, detection))
                output.insert(0, SOURCE_SHEET, sheet.name)
                output.insert(0, SOURCE_FILE, file_name)
                produced_columns_by_file[file_name] = produced_columns
                sheet_by_file[file_name] = sheet.name
                frames.append(output)
                for warning in detection.warnings + mapping.warnings:
                    issues.append(
                        ValidationIssue(
                            issue_type="auto_detection_warning",
                            message=warning,
                            severity="info",
                            file_name=file_name,
                            sheet_name=sheet.name,
                        )
                    )
                self._emit_progress(
                    progress_callback,
                    5 + int(file_index / total_files * 65),
                    f"{file_index}/{len(files)} 파일 정리 완료: {file_name}",
                )
            except Exception as exc:
                issues.append(failed_file_issue(path, exc, file_name))

        self._emit_progress(progress_callback, 74, "파일을 하나의 표로 합치는 중")
        result = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
        resolved_sort_columns = [
            column for column in (sort_key_columns or []) if column in result.columns
        ]
        if resolved_sort_columns:
            result = result.sort_values(by=resolved_sort_columns, kind="stable", ignore_index=True, key=sort_ranks)
            mapping_records.append(
                {
                    "역할": "기준열 정렬",
                    "파일명": "",
                    "시트명": "",
                    "원본 컬럼": ", ".join(resolved_sort_columns),
                    "표준 컬럼": "",
                    "신뢰도": 1.0,
                    "추천 방식": "사용자가 선택한 기준열 값 순서로 합친 결과를 정렬",
                    "검토 메모": "",
                }
            )
        if not result.empty:
            self._emit_progress(progress_callback, 78, "결과 값 검증 중")
            issues.extend(self.validation_engine.validate_frame(result, validation_profile))
            issues.extend(self._one_sided_column_issues(result, produced_columns_by_file, sheet_by_file))
            issues.extend(self._total_row_issues(result))
            issues.extend(self._repeated_key_issues(result, resolved_sort_columns))
            issues = self._attach_result_indices(result, issues)
        self._emit_progress(progress_callback, 84, "결과표 정리 중")
        public_result = self._drop_tracking_columns(result)
        summary = {
            "workflow": workflow_template.name if workflow_template else "사용자 지정 수합",
            "file_count": len(files),
            "successful_file_count": len(frames),
            "row_count": len(public_result),
            "issue_count": len(issues),
            "validation_issue_count": sum(
                1
                for issue in issues
                if issue.issue_type
                in {
                    "required_column_missing",
                    "required_value_missing",
                    "numeric_value_invalid",
                    "date_value_invalid",
                    "duplicate_business_key",
                }
            ),
            "mapped_column_count": mapping_count,
        }
        if resolved_sort_columns:
            summary["sort_key_columns"] = ", ".join(resolved_sort_columns)
        return JobResult(result_frame=public_result, issues=issues, summary=summary, mapping_records=mapping_records)

    def merge_files_by_columns(
        self,
        files: list[str | Path],
        scan_rows: int | str = 30,
        merge_plans_by_file: dict[str, dict[str, object]] | None = None,
        max_rows_per_file: int | None = None,
        preferred_base_key_columns: tuple[str, ...] | None = None,
        progress_callback: ProgressCallback | None = None,
    ) -> JobResult:
        loaded: list[tuple[int, Path, str, pd.DataFrame, list[tuple[str, str, int]]]] = []
        issues: list[ValidationIssue] = []
        mapping_records: list[dict[str, object]] = []
        used_sheets: list[str] = []

        labels = file_labels(files)
        total_files = max(len(files), 1)
        for file_index, file in enumerate(files, start=1):
            path = Path(file)
            file_name = labels[path]
            try:
                self._emit_progress(
                    progress_callback,
                    5 + int((file_index - 1) / total_files * 35),
                    f"{file_index}/{len(files)} 파일 읽는 중: {file_name}",
                )
                source = self.loader.load(path, max_rows=max_rows_per_file)
                sheet = self.sheet_detector.select(source, prefer=used_sheets)
                used_sheets.append(sheet.name)
                issues.extend(self._left_out_sheet_issues(sheet, file_name))
                detection = self.header_detector.detect(sheet, scan_rows=scan_rows)
                table = self.header_detector.apply(sheet, detection)
                places = [(file_name, sheet.name, row) for row in self.header_detector.source_rows(sheet, detection)]
                loaded.append((file_index, path, sheet.name, table, places))
                mapping_records.append(
                    {
                        "역할": "헤더 자동탐지",
                        "파일명": file_name,
                        "시트명": sheet.name,
                        "원본 컬럼": "",
                        "표준 컬럼": "",
                        "신뢰도": detection.confidence,
                        "추천 방식": f"{detection.header_row_number}행을 헤더로 자동 선택",
                        "검토 메모": "; ".join(detection.warnings),
                    }
                )
                self._emit_progress(
                    progress_callback,
                    5 + int(file_index / total_files * 35),
                    f"{file_index}/{len(files)} 파일 읽기 완료: {file_name}",
                )
            except Exception as exc:
                issues.append(failed_file_issue(path, exc, file_name))

        if not loaded:
            return JobResult(
                result_frame=pd.DataFrame(),
                issues=issues,
                summary={
                    "workflow": "열 방향 파일 합치기",
                    "file_count": len(files),
                    "successful_file_count": 0,
                    "row_count": 0,
                    "column_count": 0,
                    "issue_count": len(issues),
                },
                mapping_records=mapping_records,
            )

        self._emit_progress(progress_callback, 43, "기준 표 준비 중")
        base_index, base_path, base_sheet, base_table, base_places = loaded[0]
        if base_index != 1:
            # 둘째 파일을 기준으로 삼으면 묻지 않고 다른 표가 나온다.
            reason = next(issue.message for issue in issues if issue.issue_type == "file_processing_failed")
            raise FileReadError(f"기준이 되는 첫 파일을 읽지 못해 열 합치기를 멈췄습니다. {labels[Path(files[0])]}: {reason}")
        result = base_table.reset_index(drop=True).copy()
        result_places = list(base_places)  # 결과표의 행마다 원본이 어느 파일 몇 행인지
        column_places: dict[str, dict[int, Place]] = {}  # 뒤에 붙인 열의 칸마다 원본이 어느 파일 몇 행인지
        mapping_records.append(
            {
                "역할": "첫 파일",
                "파일명": labels[base_path],
                "시트명": base_sheet,
                "원본 컬럼": "",
                "표준 컬럼": "",
                "신뢰도": 1.0,
                "추천 방식": "이 파일의 행을 왼쪽에 그대로 두었습니다.",
                "검토 메모": "나머지 파일은 기준값으로 짝을 찾아 오른쪽에 붙였습니다.",
            }
        )

        planner = AutoLookupPlanner()
        merger = MergeEngine()
        merge_total = max(len(loaded) - 1, 1)
        for merge_index, (file_order, path, sheet_name, table, places) in enumerate(loaded[1:], start=1):
            file_name = labels[path]
            column_suffix = f"_{file_name.removesuffix(path.suffix)}"
            reference = table.reset_index(drop=True).copy()
            try:
                self._emit_progress(
                    progress_callback,
                    45 + int((merge_index - 1) / merge_total * 35),
                    f"{file_order}번째 파일 키 찾는 중: {file_name}",
                )
                manual_plan = self._mapping_for_file(merge_plans_by_file, path)
                if manual_plan:
                    reference_keys = tuple(manual_plan.get("source_key_columns", ()))
                    target_keys = tuple(manual_plan.get("base_key_columns", ()))
                    value_columns = tuple(manual_plan.get("value_columns", ()))
                    if not reference_keys or not target_keys or not value_columns:
                        raise ValueError("열 합치기 수동 설정에 키 또는 가져올 컬럼이 없습니다.")
                    normalization = str(
                        manual_plan.get("normalization")
                        or planner.infer_key_normalization(reference, result, reference_keys, target_keys)
                    )
                    if normalization not in {"text", "loose_numeric"}:
                        normalization = "text"
                    key_spec = KeySpec(
                        reference_key_columns=reference_keys,
                        target_key_columns=target_keys,
                        normalization=normalization,  # type: ignore[arg-type]
                    )
                    result, _extra = self._attach_columns(
                        merger, reference, result, key_spec, value_columns, column_suffix, False,
                        issues, file_order, file_name, places, result_places, column_places,
                    )
                    mapping_records.append(
                        {
                            "역할": "사용자 선택 키 컬럼",
                            "파일명": file_name,
                            "시트명": sheet_name,
                            "기준표 컬럼": " + ".join(reference_keys),
                            "대상표 컬럼": " + ".join(target_keys),
                            "신뢰도": 1.0,
                            "추천 방식": "미리보기 화면에서 사용자가 선택",
                            "검토 메모": "앞자리 0 차이는 같은 숫자 키로 맞춰 비교했습니다."
                            if normalization == "loose_numeric"
                            else "",
                        }
                    )
                    for value_column in value_columns:
                        mapping_records.append(
                            {
                                "역할": "사용자 선택 가져올 컬럼",
                                "파일명": file_name,
                                "시트명": sheet_name,
                                "기준표 컬럼": value_column,
                                "대상표 컬럼": "",
                                "신뢰도": 1.0,
                                "추천 방식": "미리보기 화면에서 사용자가 선택",
                                "검토 메모": "",
                            }
                        )
                    self._emit_progress(
                        progress_callback,
                        45 + int(merge_index / merge_total * 35),
                        f"{file_order}번째 파일 열 붙이기 완료: {file_name}",
                    )
                    continue

                base_key_columns = tuple(
                    column for column in (preferred_base_key_columns or ()) if column in result.columns
                )
                if base_key_columns:
                    reference_key_columns = self._resolve_reference_key_columns(reference, base_key_columns)
                    plan = planner.infer_lookup_plan(
                        reference,
                        result,
                        preferred_reference_key_columns=reference_key_columns,
                        preferred_target_key_columns=base_key_columns,
                        preferred_value_columns=tuple(
                            str(column)
                            for column in reference.columns
                            if str(column) not in set(reference_key_columns)
                        ),
                    )
                    mapping_records.append(
                        {
                            "역할": "사용자 선택 기준열",
                            "파일명": file_name,
                            "시트명": sheet_name,
                            "기준표 컬럼": " + ".join(reference_key_columns),
                            "대상표 컬럼": " + ".join(base_key_columns),
                            "신뢰도": 1.0,
                            "추천 방식": "합치기 화면에서 사용자가 선택한 기준열",
                            "검토 메모": "기준열을 제외한 이 파일의 모든 컬럼을 오른쪽에 붙입니다. 이름이 겹치면 _파일명이 붙습니다.",
                        }
                    )
                else:
                    plan = planner.infer_lookup_plan(reference, result)
                result, extra_columns = self._attach_columns(
                    merger, reference, result, plan.key_spec, plan.value_columns, column_suffix, not base_key_columns,
                    issues, file_order, file_name, places, result_places, column_places,
                )
                for source_column, output_column in extra_columns.items():
                    mapping_records.append(
                        {
                            "역할": "가져올 컬럼",
                            "파일명": file_name,
                            "시트명": sheet_name,
                            "기준표 컬럼": source_column,
                            "대상표 컬럼": "",
                            "신뢰도": 1.0,
                            "추천 방식": f"이미 있는 열이지만 값이 다른 행이 있어 '{output_column}'(으)로 따로 붙였습니다.",
                            "검토 메모": "",
                        }
                    )
                for warning in plan.warnings:
                    issues.append(
                        ValidationIssue(
                            issue_type="auto_key_warning",
                            message=warning,
                            severity="warning",
                            file_name=file_name,
                            sheet_name=sheet_name,
                        )
                    )
                for row in plan.evidence_rows:
                    evidence = dict(row)
                    evidence["파일명"] = file_name
                    evidence["시트명"] = sheet_name
                    mapping_records.append(evidence)
                self._emit_progress(
                    progress_callback,
                    45 + int(merge_index / merge_total * 35),
                    f"{file_order}번째 파일 열 붙이기 완료: {file_name}",
                )
            except Exception as exc:
                raise ValueError(
                    f"{file_order}번째 파일({file_name})의 열 합치기를 중단했습니다. "
                    f"키 컬럼을 확인하거나 행 합치기를 선택하세요. 원인: {exc.args[0] if isinstance(exc, KeyError) and exc.args else exc}"
                ) from exc

        self._emit_progress(progress_callback, 84, "결과표 정리 중")
        summary = {
            "workflow": "열 방향 파일 합치기",
            "file_count": len(files),
            "successful_file_count": len(loaded),
            "row_count": len(result),
            "column_count": len(result.columns),
            "issue_count": len(issues),
        }
        return JobResult(result_frame=result, issues=issues, summary=summary, mapping_records=mapping_records)

    def _emit_progress(self, callback: ProgressCallback | None, percent: int, message: str) -> None:
        if callback is None:
            return
        callback(max(0, min(int(percent), 100)), message)

    def _resolve_reference_key_columns(
        self,
        reference: pd.DataFrame,
        base_key_columns: tuple[str, ...],
    ) -> tuple[str, ...]:
        reference_columns = [str(column) for column in reference.columns]
        mapping = self.mapper.map_columns(reference_columns, list(base_key_columns), threshold=0.70)
        resolved: list[str] = []
        for base_column in base_key_columns:
            if base_column in reference_columns:
                resolved.append(base_column)
                continue
            matched = mapping.target_to_source.get(base_column)
            if not matched:
                raise KeyError(f"선택한 기준열과 맞는 컬럼을 이 파일에서 찾지 못했습니다: {base_column}")
            resolved.append(matched)
        return tuple(resolved)

    def _total_row_issues(self, result: pd.DataFrame) -> list[ValidationIssue]:
        """제출 파일에 있던 합계 줄. 지우지 않고 알린다. 합친 표에서 다시 더하면 두 번 들어간다."""
        totals = result[total_row_mask(self._drop_tracking_columns(result))]
        return [
            ValidationIssue(
                issue_type="total_rows_included",
                message=f"원본에 있던 합계 줄 {len(rows)}개가 함께 들어갔습니다. 합친 표에서 다시 더하면 두 번 계산됩니다.",
                file_name=str(file_name),
                sheet_name=str(sheet_name),
                row_number=int(rows[SOURCE_ROW].min()),
                details={"result_indices": [int(index) for index in rows.index]},
            )
            for (file_name, sheet_name), rows in totals.groupby([SOURCE_FILE, SOURCE_SHEET], sort=False)
        ]

    def _repeated_key_issues(self, result: pd.DataFrame, key_columns: list[str]) -> list[ValidationIssue]:
        """행 합치기에서 고른 기준열의 값이 여러 행에 나오면 한 줄로 알린다. 달마다 낸 자료면 정상이라 행을 칠하지 않는다."""
        if not key_columns:
            return []
        rows = result[~total_row_mask(self._drop_tracking_columns(result))]
        keys = build_key_series(rows, tuple(key_columns), "loose_numeric")
        repeated = keys[(keys != "") & keys.duplicated(keep=False)]
        if repeated.empty:
            return []
        groups = list(repeated.groupby(repeated, sort=False).groups.items())

        def place(index: int) -> str:
            return f"{result.at[index, SOURCE_FILE]} {result.at[index, SOURCE_ROW]}행"

        examples = "; ".join(
            f"{key.replace(chr(31), ' / ')}({', '.join(map(place, list(indices)[:EXAMPLE_LIMIT]))}"
            + (f" 외 {len(indices) - EXAMPLE_LIMIT}행)" if len(indices) > EXAMPLE_LIMIT else ")")
            for key, indices in groups[:EXAMPLE_LIMIT]
        )
        return [
            ValidationIssue(
                issue_type="repeated_key",
                message=f"'{', '.join(key_columns)}' 값이 같은 행이 여러 개인 대상이 {len(groups)}개입니다: {examples}"
                + (" 등" if len(groups) > EXAMPLE_LIMIT else ""),
                severity="info",
                details={"result_columns": key_columns, "result_indices": [int(index) for index in repeated.index], "mark_cells": False},
            )
        ]

    def _left_out_sheet_issues(self, sheet: SheetData, file_name: str) -> list[ValidationIssue]:
        return left_out_issues({"left_out_message": left_out_message(sheet), "file_name": file_name, "sheet_name": sheet.name})

    def _attach_columns(
        self,
        merger: MergeEngine,
        reference: pd.DataFrame,
        result: pd.DataFrame,
        key_spec: KeySpec,
        value_columns: tuple[str, ...],
        column_suffix: str,
        attach_different: bool,
        issues: list[ValidationIssue],
        file_order: int,
        file_name: str,
        places: list[Place],
        result_places: list[Place],
        column_places: dict[str, dict[int, Place]],
    ) -> tuple[pd.DataFrame, dict[str, str]]:
        """파일 하나의 열을 결과표에 붙인다. 이미 있는 열과 값이 다르면 알리고, attach_different면 그 열도 따로 붙인다.

        붙인 뒤의 결과표와, 값이 달라 더 붙인 열(원래 이름: 결과 이름)을 돌려준다.
        """
        paired = pair_keys(reference, result, key_spec)
        matched = merger.match_rows(reference, result, key_spec, paired)
        shared = self._shared_columns(reference, result, key_spec)
        differences = {column: self._value_differences(reference[column], result[target], matched) for column, target in shared.items()}
        for column, target in shared.items():
            differences[column], same = self._split_leading_zeros(reference[column], result[target], differences[column])
            self._add_same_value_issue(issues, target, same, matched, places, column_places.get(target, {}), result_places)
        extra = [column for column in shared if attach_different and differences[column] and column not in value_columns]
        chosen = {*value_columns, *extra}
        ordered = [*value_columns, *extra] if not extra else [column for column in reference.columns if column in chosen]
        names = merger.output_column_names(ordered, result.columns, column_suffix)

        for column, target in shared.items():
            origins = column_places.get(target, {})
            self._add_difference_issues(
                issues,
                [(index, origins.get(index, result_places[index]), places[matched[index]], left, right) for index, left, right in differences[column]],
                target,
                names.get(column),
                (file_order, file_name),
            )
        self._add_leading_zero_issue(issues, reference, result, key_spec, matched, places, result_places)

        merged = merger.merge_lookup(
            reference,
            result,
            key_spec,
            ordered,
            output_suffix=column_suffix,
            include_unmatched_reference=True,
            # 기준열을 직접 고르면 이 파일의 열을 모두 따로 붙이므로 채울 칸이 없다.
            shared_columns={column: target for column, target in shared.items() if column not in value_columns},
            paired=paired,
        )
        attached_places = {index: places[row] for index, row in matched.items()}
        column_places.update({name: attached_places for name in names.values()})
        self._add_column_merge_issues(issues, merged.issues, file_order, file_name, places, result_places, result, key_spec)
        return merged.result_frame, {column: names[column] for column in extra}

    def _shared_columns(self, reference: pd.DataFrame, result: pd.DataFrame, key_spec: KeySpec) -> dict[str, str]:
        """두 표에 모두 있는 열(붙일 파일의 이름: 결과표의 이름). 기준열과 파일마다 새로 매기는 번호는 뺀다."""
        keys = {*key_spec.target_columns()}
        by_title: dict[str, str] = {}
        for column in result.columns:
            if column not in keys:
                by_title.setdefault(normalize_header(column), column)
        shared: dict[str, str] = {}
        for column in reference.columns:
            target = column if column in result.columns and column not in keys else by_title.get(normalize_header(column))
            if target is None or column in key_spec.reference_key_columns or target in shared.values():
                continue
            if not (counts_rows(column, reference[column]) and counts_rows(target, result[target])):
                shared[column] = target
        return shared

    def _value_differences(
        self, reference_values: pd.Series, result_values: pd.Series, matched: dict[int, int]
    ) -> list[tuple[int, object, object]]:
        """짝이 맞은 행 가운데 값이 다른 것(결과 행, 있던 값, 붙일 파일의 값). 붙일 파일이 빈칸이면 잃는 값이 없어 뺀다."""
        found = []
        lefts, rights = result_values.tolist(), reference_values.tolist()
        for index, row in matched.items():
            left, right = lefts[index], rights[row]
            if is_blank(right) or (not is_blank(left) and normalize_key_value(left) == normalize_key_value(right)):
                continue
            if is_blank(left) or not only_notation_differs(left, right):
                found.append((index, left, right))
        return found

    def _split_leading_zeros(
        self, reference_values: pd.Series, result_values: pd.Series, differences: list[tuple[int, object, object]]
    ) -> tuple[list[tuple[int, object, object]], list[tuple[int, object, object]]]:
        """값이 다른 행을 정말 다른 것과 '000002'와 2처럼 앞자리 0만 다른 것으로 나눈다. 한 표에 0012와 12가 함께 있으면 다른 값이다."""
        if not any(looks_like_numeric_id_mismatch(left, right) for _index, left, right in differences):
            return differences, []
        apart = set().union(
            *(
                zero_variants(values.map(lambda value: normalize_key_value(value, "loose_numeric")), values.map(normalize_key_value))
                for values in (reference_values, result_values)
            )
        )
        different, same = [], []
        for item in differences:
            is_same = looks_like_numeric_id_mismatch(item[1], item[2]) and normalize_key_value(item[1], "loose_numeric") not in apart
            (same if is_same else different).append(item)
        return different, same

    def _add_same_value_issue(
        self,
        issues: list[ValidationIssue],
        column: str,
        same: list[tuple[int, object, object]],
        matched: dict[int, int],
        places: list[Place],
        origins: dict[int, Place],
        result_places: list[Place],
    ) -> None:
        if not same:
            return
        found = [(origins.get(index, result_places[index]), places[matched[index]], left, right) for index, left, right in same]
        examples = "; ".join(
            f"{ours[0]} {ours[2]}행 '{display_value(left)}', {theirs[0]} {theirs[2]}행 '{display_value(right)}'"
            for ours, theirs, left, right in found[:EXAMPLE_LIMIT]
        )
        file_name, sheet_name, row_number = found[0][0]
        issues.append(
            ValidationIssue(
                issue_type="leading_zero_same",
                message=f"'{column}' 열에 앞자리 0만 다른 값이 {len(same)}행 있어 같은 값으로 보았습니다: {examples}"
                + (" 등" if len(same) > EXAMPLE_LIMIT else "")
                + ". 결과에는 앞의 값을 두었습니다.",
                severity="info",
                file_name=file_name,
                sheet_name=sheet_name,
                row_number=row_number,
                details={"result_columns": [column], "result_indices": [index for index, _left, _right in same], "mark_cells": False},
            )
        )

    def _add_difference_issues(
        self,
        issues: list[ValidationIssue],
        differences: list[tuple[int, Place, Place, object, object]],
        column: str,
        attached_name: str | None,
        file: tuple[int, str],
    ) -> None:
        columns = [column, attached_name] if attached_name else [column]
        where = f"결과에는 앞의 값을 두고, 뒤의 값은 '{attached_name}' 열에 넣었습니다." if attached_name else "결과에는 앞의 값만 있습니다."
        blank_where = f"결과의 '{column}' 열은 빈칸으로 두고 값은 '{attached_name}' 열에 넣었습니다." if attached_name else "결과에도 빈칸으로 두었습니다."
        blanks = [item for item in differences if is_blank(item[3])]
        filled = [item for item in differences if not is_blank(item[3])]

        def add(message: str, items: list[tuple[int, Place, Place, object, object]]) -> None:
            file_name, sheet_name, row_number = items[0][1]
            issues.append(
                ValidationIssue(
                    issue_type="shared_value_differs",
                    message=message,
                    file_name=file_name,
                    sheet_name=sheet_name,
                    row_number=row_number,
                    details={"result_columns": columns, "result_indices": [item[0] for item in items], "difference_count": len(items)},
                )
            )

        def pair(item: tuple[int, Place, Place, object, object]) -> str:
            _index, (left_file, _s, left_row), (right_file, _t, right_row), left, right = item
            left_text = "빈칸" if is_blank(left) else f"'{display_value(left)}'"
            return f"{left_file} {left_row}행은 {left_text}, {right_file} {right_row}행은 '{display_value(right)}'"

        # 열을 따로 붙이지 않았으면 결과표에서 견줄 수 없으므로 줄이지 않는다.
        limit = VALUE_DIFFERENCE_LIMIT if attached_name else len(filled)
        for item in filled[:limit]:
            add(f"{pair(item)}입니다. {where}", [item])
        if filled[limit:]:
            add(
                f"그 밖에 {len(filled) - limit}행도 {file[0]}번째 파일({file[1]})의 값이 다릅니다. "
                f"결과 시트에서 '{column}' 열과 '{attached_name}' 열을 견줘 보세요.",
                filled[limit:],
            )
        if blanks:
            examples = "; ".join(pair(item) for item in blanks[:EXAMPLE_LIMIT])
            more = f" 등 {len(blanks)}행" if len(blanks) > EXAMPLE_LIMIT else ""
            add(f"앞 파일에는 빈칸인데 {file[0]}번째 파일({file[1]})에는 값이 있습니다: {examples}{more}. {blank_where}", blanks)

    def _add_leading_zero_issue(
        self,
        issues: list[ValidationIssue],
        reference: pd.DataFrame,
        result: pd.DataFrame,
        key_spec: KeySpec,
        matched: dict[int, int],
        places: list[Place],
        result_places: list[Place],
    ) -> None:
        """'00123'과 123을 같은 사람으로 보고 맞췄으면 알린다. 숫자로 저장하다 0이 빠진 것인지 다른 번호인지는 담당자만 안다."""
        if key_spec.normalization != "loose_numeric":
            return
        left = build_key_series(result, key_spec.target_columns())
        right = build_key_series(reference, key_spec.reference_key_columns)
        found = [(index, row) for index, row in matched.items() if left[index] != right[row]]
        if not found:
            return

        def text(place: Place, key: str) -> str:
            return f"{place[0]} {place[2]}행 '{key.replace(chr(31), ' / ')}'"

        examples = "; ".join(
            f"{text(result_places[index], left[index])}, {text(places[row], right[row])}" for index, row in found[:EXAMPLE_LIMIT]
        )
        file_name, sheet_name, row_number = result_places[found[0][0]]
        issues.append(
            ValidationIssue(
                issue_type="leading_zero_matched",
                message=f"앞자리 0만 다른 기준값 {len(found)}개를 같은 값으로 보고 맞췄습니다: {examples}" + (" 등" if len(found) > EXAMPLE_LIMIT else ""),
                severity="info",
                file_name=file_name,
                sheet_name=sheet_name,
                row_number=row_number,
                details={
                    "result_columns": list(key_spec.target_columns()),
                    "result_indices": [index for index, _row in found],
                    "mark_cells": False,
                },
            )
        )

    def _add_column_merge_issues(
        self,
        issues: list[ValidationIssue],
        found: list[ValidationIssue],
        file_order: int,
        file_name: str,
        places: list[Place],
        result_places: list[Place],
        result: pd.DataFrame,
        key_spec: KeySpec,
    ) -> None:
        """문제가 있는 행이 어느 파일의 몇 행인지 적어 issues에 더한다. 결과표에 새로 붙은 행의 위치는 result_places에 잇는다."""
        file_label = f"{file_order}번째 파일({file_name})"
        known_duplicates = {
            (issue.file_name, issue.sheet_name, issue.row_number) for issue in issues if issue.issue_type == "target_duplicate_key"
        }
        repeated = any(issue.issue_type == "target_duplicate_key" for issue in found)
        keys = build_key_series(result, key_spec.target_columns()).tolist() if repeated else []
        same_key_texts: dict[int, str] = {}  # 같은 기준값의 행마다 되풀이해 만들지 않는다.
        for issue in found:
            reference_index = issue.details.get("reference_index")
            if reference_index is None:
                place = result_places[issue.details["result_indices"][0]]
            else:
                place = places[reference_index]
                result_places.append(place)
            if issue.issue_type == "target_duplicate_key" and place in known_duplicates:
                continue  # 붙이는 파일마다 같은 말을 되풀이하지 않는다.
            updates = dict(zip(("file_name", "sheet_name", "row_number"), place))
            if issue.issue_type == "target_duplicate_key":
                first = issue.details["same_key_indices"][0]
                if first not in same_key_texts:
                    same_key_texts[first] = self._same_key_text(issue, keys, result_places)
                updates["message"] = f"같은 기준값이 여러 행에 있습니다({same_key_texts[first]}). " + (
                    "붙일 값이 있으면 각 행에 똑같이 들어갑니다."
                    if issue.details["attached"]
                    else "앞자리 0만 달라 같은 대상인지 알 수 없으므로 값을 붙이지 않았습니다."
                )
            elif issue.issue_type in ("leading_zero_unclear", "same_name_unclear"):
                is_zero = issue.issue_type == "leading_zero_unclear"
                ours, theirs = (
                    self._rows_text(issue.details[side], side_places, is_zero)
                    for side, side_places in (("target_rows", result_places), ("reference_rows", places))
                )
                updates["message"] = (
                    f"앞자리 0만 다른 기준값이 여럿이라({ours}) {file_label} {theirs}이 어느 것인지 정할 수 없습니다. "
                    if is_zero
                    else f"이름이 같은 행이 여럿이라({ours}) {file_label} {theirs}이 누구인지 정할 수 없습니다. "
                ) + ("값을 붙이지 않고 비워 두었습니다." if reference_index is None else "붙이지 않고 행만 추가했습니다.")
            elif issue.issue_type == "key_separator_differs":
                ours, theirs = issue.details["key_texts"]
                twin_file, _sheet, twin_row = places[issue.details["twin_index"]]
                updates["message"] = (
                    f"이 행의 '{ours}', {twin_file} {twin_row}행의 '{theirs}': 공백이나 하이픈, 대소문자만 다릅니다. "
                    "짝을 짓지 않고 두 행으로 남겼습니다."
                )
            elif issue.issue_type == "missing_required_key":
                updates["message"] = f"기준값이 비어 있어 {file_label}에서 짝을 찾지 않았습니다."
            elif issue.issue_type == "match_failed":
                updates["message"] = f"{file_label}에 해당 기준값이 없습니다."
            elif issue.issue_type == "reference_only_unmatched":
                updates["message"] = f"{file_label}에만 있는 기준값입니다. 다른 파일에는 없으니 확인하세요."
            elif issue.issue_type == "reference_duplicate_added":
                updates["message"] = f"{file_label}에 같은 기준값이 여러 건이라 짝을 정하지 못하고 행만 추가했습니다."
            elif issue.issue_type == "reference_blank_key":
                updates["message"] = f"{file_label}에서 기준값이 비어 있는 행입니다. 짝을 찾지 못해 행만 추가했습니다."
            elif issue.issue_type == "format_mismatch":
                updates["message"] = f"{file_label}의 기준값과 표시 형식이 달라 매칭에 실패했습니다."
            elif issue.issue_type == "reference_duplicate_key_blocked":
                updates["message"] = f"{file_label}에 같은 기준값이 여러 건 있어 자동 병합하지 않았습니다."
            issues.append(replace(issue, **updates))

    def _same_key_text(self, issue: ValidationIssue, keys: list[str], result_places: list[Place]) -> str:
        """기준값이 같은 행들. 앞자리 0처럼 적은 모양이 다르면 값도 적는다."""
        rows = [(row, keys[row].replace(chr(31), " / ")) for row in issue.details["same_key_indices"]]
        return self._rows_text(rows, result_places, len({text for _row, text in rows}) > 1)

    def _rows_text(self, rows: list[tuple[int, str]], places: list[Place], with_value: bool) -> str:
        files = {places[row][0] for row, _text in rows}
        parts = [
            (f"{places[row][0]} " if len(files) > 1 else "") + f"{places[row][2]}행" + (f" '{text}'" if with_value else "")
            for row, text in rows[:EXAMPLE_LIMIT]
        ]
        return ", ".join(parts) + (f" 외 {len(rows) - EXAMPLE_LIMIT}행" if len(rows) > EXAMPLE_LIMIT else "")

    def _one_sided_column_issues(
        self,
        result: pd.DataFrame,
        produced_columns_by_file: dict[str, set[str]],
        sheet_by_file: dict[str, str],
    ) -> list[ValidationIssue]:
        if result.empty or len(produced_columns_by_file) < 2 or SOURCE_FILE not in result.columns:
            return []
        all_columns: set[str] = set()
        for columns in produced_columns_by_file.values():
            all_columns.update(columns)

        issues: list[ValidationIssue] = []
        file_series = result[SOURCE_FILE].astype(str)
        for file_name, produced_columns in produced_columns_by_file.items():
            indices = [int(index) for index in result.index[file_series == file_name]]
            if not indices:
                continue
            missing_columns = sorted(column for column in all_columns if column not in produced_columns)
            for column in missing_columns:
                issues.append(
                    ValidationIssue(
                        issue_type="column_present_in_other_file",
                        message=f"{column} 열은 다른 파일에만 있어 이 파일의 행은 빈칸입니다.",
                        severity="warning",
                        file_name=file_name,
                        sheet_name=sheet_by_file.get(file_name),
                        details={"result_columns": [column], "result_indices": indices},
                    )
                )
        return issues

    def _drop_tracking_columns(self, frame: pd.DataFrame) -> pd.DataFrame:
        tracking_columns = [SOURCE_FILE, SOURCE_SHEET, SOURCE_ROW]
        return frame.drop(columns=[column for column in tracking_columns if column in frame.columns])

    def _attach_result_indices(
        self,
        result: pd.DataFrame,
        issues: list[ValidationIssue],
    ) -> list[ValidationIssue]:
        if result.empty:
            return issues
        find_indices = self._tracking_index(result)
        annotated: list[ValidationIssue] = []
        for issue in issues:
            if isinstance(issue.details, dict) and "result_indices" in issue.details:
                annotated.append(issue)
                continue
            indices = find_indices(issue)
            if not indices:
                annotated.append(issue)
                continue
            details = dict(issue.details)
            details["result_indices"] = indices
            annotated.append(replace(issue, details=details))
        return annotated

    def _tracking_index(self, result: pd.DataFrame) -> Callable[[ValidationIssue], list[int]]:
        """오류마다 결과 전체를 훑지 않도록 원본 위치별 결과 행 번호를 처음 한 번만 정리한다."""
        fields = [
            (column, attribute)
            for column, attribute in (
                (SOURCE_ROW, "row_number"),
                (SOURCE_FILE, "file_name"),
                (SOURCE_SHEET, "sheet_name"),
            )
            if column in result.columns
        ]
        texts = {column: result[column].astype(str).tolist() for column, _attribute in fields}
        indexes: dict[tuple[str, ...], dict[tuple[str, ...], list[int]]] = {}

        def find(issue: ValidationIssue) -> list[int]:
            if issue.row_number is None:
                return []
            wanted = {column: getattr(issue, attribute) for column, attribute in fields}
            columns = tuple(column for column in wanted if column == SOURCE_ROW or wanted[column])
            if not columns:
                return []
            if columns not in indexes:
                positions: dict[tuple[str, ...], list[int]] = {}
                for index, key in zip(result.index, zip(*(texts[column] for column in columns))):
                    positions.setdefault(key, []).append(int(index))
                indexes[columns] = positions
            return list(indexes[columns].get(tuple(str(wanted[column]) for column in columns), []))

        return find

    def _append_columns_by_position(
        self,
        result: pd.DataFrame,
        source: pd.DataFrame,
        file_stem: str,
    ) -> pd.DataFrame:
        output = result.reset_index(drop=True).copy()
        source_by_position = source.reset_index(drop=True).copy()
        max_rows = max(len(output), len(source_by_position))
        output = output.reindex(range(max_rows))
        source_by_position = source_by_position.reindex(range(max_rows))
        existing_columns = set(map(str, output.columns))
        for column in source_by_position.columns:
            output_column = self._unique_output_column_name(f"{file_stem}_{column}", existing_columns)
            output[output_column] = source_by_position[column]
            existing_columns.add(output_column)
        return output

    def _mapping_for_file(
        self,
        mappings_by_file: dict[str, dict[str, object]] | dict[str, dict[str, str]] | None,
        path: Path,
    ) -> dict[str, object]:
        if not mappings_by_file:
            return {}
        candidates = (str(path), str(path.resolve()), path.name)
        for candidate in candidates:
            mapping = mappings_by_file.get(candidate)
            if mapping:
                return dict(mapping)
        return {}

    def _append_unmapped_source_columns(
        self,
        output: pd.DataFrame,
        source: pd.DataFrame,
        mapped_sources: set[str],
    ) -> list[tuple[str, str]]:
        preserved: list[tuple[str, str]] = []
        for source_column in source.columns:
            if source_column in mapped_sources:
                continue
            output_column = self._unique_output_column_name(str(source_column), set(map(str, output.columns)))
            output[output_column] = source[source_column]
            preserved.append((str(source_column), output_column))
        return preserved

    def _unique_output_column_name(self, column: str, existing_columns: set[str]) -> str:
        if column not in existing_columns:
            return column
        base = f"원본_{column}"
        if base not in existing_columns:
            return base
        suffix = 2
        while f"{base}_{suffix}" in existing_columns:
            suffix += 1
        return f"{base}_{suffix}"
