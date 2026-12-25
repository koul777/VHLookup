from __future__ import annotations

import re
from collections import Counter
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from vhlookup_core.excel_comments import make_comment
from vhlookup_core.excel_output import workbook_writer, write_frame
from vhlookup_core.header import HeaderDetector
from vhlookup_core.keys import KeyRecommender, build_key_series, counts_rows, duplicate_ratio, separator_twins, spread_sample
from vhlookup_core.loader import ExcelLoader
from vhlookup_core.mapper import ColumnMapper, names_conflict, numbers_differ
from vhlookup_core.models import SheetData
from vhlookup_core.normalization import (
    display_value,
    is_total_label,
    normalize_header,
    normalize_key_parts,
    only_notation_differs,
    total_row_mask,
)
from vhlookup_core.sheet import SheetDetector


COLUMN_SCORE_ROW_LIMIT = 1000
WIDTH_SCAN_ROW_LIMIT = 200
CELL_TEXT_LIMIT = 30_000  # 엑셀 한 칸에는 32,767자까지 들어간다.
LARGE_DIFF_MARK_CELL_LIMIT = 20_000
MAX_DIFF_COMMENT_COUNT = 20_000
ProgressCallback = Callable[[int, str], None]
# 행을 맞출 열의 이름. 앞에 있을수록 먼저 쓴다. 전화번호와 계좌번호는 사람이 그대로여도 바뀐다.
KEY_NAME_WORDS = ("사번", "직원번호", "사원번호", "기관코드", "학교코드", "코드", "id", "번호")
CHANGING_NUMBER_WORDS = ("전화", "휴대", "핸드폰", "연락처", "팩스", "내선", "계좌", "우편", "차량")
SUMMARY_LABELS = {
    "workflow": "업무",
    "before_file": "전 파일",
    "after_file": "후 파일",
    "before_sheet": "전 파일 시트",
    "after_sheet": "후 파일 시트",
    "compare_basis": "비교 기준",
    "before_rows": "전 파일 행 수",
    "after_rows": "후 파일 행 수",
    "matched_column_count": "비교한 컬럼 수",
    "changed_cell_count": "값이 달라진 셀 수",
    "notation_only_cell_count": "값은 같고 표기만 다른 셀 수(쉼표, 날짜 기호 등)",
    "missing_row_count": "후 파일에서 빠진 행 수",
    "added_row_count": "후 파일에 추가된 행 수",
    "before_only_column_count": "전 파일에만 있는 컬럼 수",
    "after_only_column_count": "후 파일에만 있는 컬럼 수",
    "matched_key_count": "양쪽에 모두 있는 기준값 수",
    "blank_key_rows_before": "전 파일의 기준값 빈 행 수",
    "blank_key_rows_after": "후 파일의 기준값 빈 행 수",
    "key_match_rate": "기준값 일치 비율",
    "comparison_warning": "주의",
    "sheet_notice": "비교하지 않은 시트",
    "renumbered_columns": "값을 비교하지 않은 열(새로 매긴 번호, 원본 파일명)",
}


@dataclass
class CellComment:
    row_index: int
    column_name: str
    message: str
    fill: str = "FDE68A"


@dataclass
class WorkbookDiffResult:
    before_frame: pd.DataFrame
    after_frame: pd.DataFrame
    diff_frame: pd.DataFrame
    column_frame: pd.DataFrame
    row_frame: pd.DataFrame
    summary: dict[str, Any]
    comments: list[CellComment] = field(default_factory=list)
    before_to_after: dict[str, str] = field(default_factory=dict)
    before_rows: list[int] = field(default_factory=list)  # 표의 순번마다 원본 엑셀의 행 번호
    after_rows: list[int] = field(default_factory=list)
    key_columns: tuple[str, ...] = ()  # 행을 맞춘 기준열. 비어 있으면 행 순서로 비교했다.
    key_notes: list[dict[str, object]] = field(default_factory=list)  # 적은 모양만 다른 기준값. 확인사항에 넣을 줄


class WorkbookDiffEngine:
    def __init__(
        self,
        loader: ExcelLoader | None = None,
        header_detector: HeaderDetector | None = None,
        sheet_detector: SheetDetector | None = None,
        mapper: ColumnMapper | None = None,
        key_recommender: KeyRecommender | None = None,
    ) -> None:
        self.loader = loader or ExcelLoader()
        self.header_detector = header_detector or HeaderDetector()
        self.sheet_detector = sheet_detector or SheetDetector(self.header_detector)
        self.mapper = mapper or ColumnMapper()
        self.key_recommender = key_recommender or KeyRecommender(self.mapper)

    def compare_files(
        self,
        before_file: str | Path,
        after_file: str | Path,
        scan_rows: int | str = 30,
        column_mapping_override: dict[str, str] | None = None,
        replace_column_mapping: bool = False,
        key_columns: tuple[str, ...] | None = None,
        max_rows_per_file: int | None = None,
        progress_callback: ProgressCallback | None = None,
        expected_key_columns: tuple[str, ...] = (),
    ) -> WorkbookDiffResult:
        """전/후 파일을 비교한다. expected_key_columns는 미리보기에서 보여 준 기준열로, 전체 자료에서 쓸 수 없으면 행 순서로 바꾸지 않고 멈춘다."""
        before_path = Path(before_file)
        after_path = Path(after_file)
        self._emit_progress(progress_callback, 8, "수정 전 파일 읽는 중")
        before_choices = self.sheet_detector.same_form_sheets(self.loader.load(before_path, max_rows=max_rows_per_file))
        self._emit_progress(progress_callback, 22, "수정 후 파일 읽는 중")
        after_choices = self.sheet_detector.same_form_sheets(self.loader.load(after_path, max_rows=max_rows_per_file))
        # '1월'은 '1월'과 비교한다. 따로 고르면 자료가 많은 달이 뽑혀 다른 달끼리 비교하게 된다.
        shared_names = [sheet.name for sheet in before_choices if sheet.name in {other.name for other in after_choices}]
        before_sheet = self.sheet_detector.pick(before_choices, prefer=shared_names)
        after_sheet = self.sheet_detector.pick(after_choices, prefer=shared_names)
        before_frame, before_rows = self._table(before_sheet, scan_rows)
        after_frame, after_rows = self._table(after_sheet, scan_rows)

        self._emit_progress(progress_callback, 38, "전/후 컬럼 매칭 중")
        before_to_after = {} if replace_column_mapping else self.suggest_column_mapping(before_frame, after_frame)
        if column_mapping_override:
            invalid = [
                f"{before_column} → {after_column}"
                for before_column, after_column in column_mapping_override.items()
                if before_column not in before_frame.columns or after_column not in after_frame.columns
            ]
            if invalid:
                raise ValueError("선택한 컬럼 매칭을 파일에서 찾지 못했습니다: " + ", ".join(invalid))
            before_to_after.update(column_mapping_override)
        if len(set(before_to_after.values())) != len(before_to_after):
            raise ValueError("후 파일의 같은 컬럼을 두 번 연결했습니다. 컬럼 매칭을 확인하세요.")
        after_aligned = pd.DataFrame(index=after_frame.index)
        for before_column, after_column in before_to_after.items():
            after_aligned[before_column] = after_frame[after_column]

        common_columns = [column for column in before_frame.columns if column in after_aligned.columns]
        before_only_columns = [column for column in before_frame.columns if column not in common_columns]
        after_only_columns = [column for column in after_frame.columns if column not in set(before_to_after.values())]
        if key_columns:
            missing_keys = [column for column in key_columns if column not in common_columns]
            if missing_keys:
                raise ValueError(f"선택한 비교 기준열을 양쪽 파일에서 찾지 못했습니다: {', '.join(missing_keys)}")
        # 합계 줄은 사번이 비어 있어도 되고 소계는 여러 번 나온다. 기준열을 선택하거나 검사할 때는 빼고, 줄 이름으로 따로 맞춘다.
        before_totals, after_totals = total_row_mask(before_frame), total_row_mask(after_frame)
        resolved_key_columns = tuple(key_columns or ())
        if not resolved_key_columns:
            resolved_key_columns = self._choose_key_columns(before_frame[~before_totals], after_aligned[~after_totals], common_columns)
        if not resolved_key_columns and expected_key_columns:
            before_keys = build_key_series(before_frame, expected_key_columns, "loose_numeric")[~before_totals]
            after_keys = build_key_series(after_aligned, expected_key_columns, "loose_numeric")[~after_totals]
            bad_rows = self._bad_key_rows(before_keys, after_keys, before_rows, after_rows, blank=None)
            reason = f"이 값이 겹치거나 빈 행이 있습니다({bad_rows})" if bad_rows else "두 파일의 이 값이 절반도 맞지 않습니다"
            raise ValueError(
                f"앞부분 미리보기에서는 '{', '.join(expected_key_columns)}'(으)로 행을 맞췄지만 전체 자료에는 {reason}. "
                "행 순서로 비교하면 모든 행이 달라진 것으로 나올 수 있어 멈췄습니다. 원본에서 그 행을 고치거나 '컬럼 매칭 수정'에서 다른 기준열을 선택하세요."
            )
        compare_columns = [column for column in common_columns if column not in resolved_key_columns]
        # 한 사람이 빠지면 그 아래 연번이 모두 바뀌고, 이 도구로 정리한 파일은 '원본 파일명'이 모두 다르다.
        # 기준열로 행을 맞췄으면 그런 차이는 알리지 않는다.
        renumbered_columns = [
            column
            for column in compare_columns
            if resolved_key_columns
            and all(
                counts_rows(column, values) or (column == "원본 파일명" and values.nunique() <= 1)
                for values in (before_frame.loc[~before_totals, column], after_aligned.loc[~after_totals, column])
            )
        ]
        compare_columns = [column for column in compare_columns if column not in renumbered_columns]

        diff_rows: list[dict[str, Any]] = []
        row_rows: list[dict[str, Any]] = []
        comments: list[CellComment] = []
        key_notes: list[dict[str, object]] = []

        if resolved_key_columns:
            key_normalization = self._infer_key_normalization(before_frame, after_aligned, resolved_key_columns)
            before_keys = build_key_series(before_frame, resolved_key_columns, key_normalization)
            after_keys = build_key_series(after_aligned, resolved_key_columns, key_normalization)
            self._name_total_rows((before_keys, before_frame, before_totals), (after_keys, after_frame, after_totals))
            duplicated = self._bad_key_rows(before_keys, after_keys, before_rows, after_rows, blank=False)
            if duplicated:
                raise ValueError(
                    f"비교 기준열에 중복값이 있어 행을 정확히 대조할 수 없습니다({duplicated}). "
                    "원본에서 그 행을 확인하고, 겹치지 않는 기준열을 선택하거나 기준열을 두 개 선택하세요."
                )
            blank_rows = self._bad_key_rows(before_keys, after_keys, before_rows, after_rows, blank=True)
            if blank_rows:
                raise ValueError(
                    f"비교 기준열에 빈 값이 있어 일부 행이 누락될 수 있습니다({blank_rows}). "
                    "원본에서 그 행의 값을 채우거나 값이 모두 있는 기준열을 선택하세요."
                )
            key_notes = self._key_notes(before_frame, after_aligned, before_keys, after_keys, resolved_key_columns, before_rows, after_rows)
            self._emit_progress(progress_callback, 58, "키 기준으로 행과 셀 비교 중")
            notation_only_count = self._compare_by_key(
                before_frame,
                after_frame,
                after_aligned,
                before_to_after,
                before_keys,
                after_keys,
                compare_columns,
                diff_rows,
                row_rows,
                comments,
                before_rows,
                after_rows,
                progress_callback,
            )
            compare_basis = "키 컬럼: " + ", ".join(resolved_key_columns)
            matched_keys = set(before_keys[before_keys != ""]) & set(after_keys[after_keys != ""])
            key_review = {
                "matched_key_count": len(matched_keys),
                "blank_key_rows_before": int((before_keys == "").sum()),
                "blank_key_rows_after": int((after_keys == "").sum()),
                "key_match_rate": round(len(matched_keys) / max(len(before_keys), len(after_keys), 1), 4),
            }
        else:
            self._emit_progress(progress_callback, 58, "행 순서 기준으로 셀 비교 중")
            notation_only_count = self._compare_by_position(
                before_frame,
                after_frame,
                after_aligned,
                before_to_after,
                compare_columns,
                diff_rows,
                row_rows,
                comments,
                before_rows,
                after_rows,
                progress_callback,
            )
            compare_basis = "행 순서"
            key_review = {"comparison_warning": "고유한 비교 기준열을 찾지 못해 행 순서대로 비교했습니다. 행 순서가 바뀐 파일은 결과를 직접 확인하세요."}

        column_rows = []
        for column in common_columns:
            column_rows.append(
                {
                    "상태": "양쪽 모두 있음",
                    "전 파일 컬럼": column,
                    "후 파일 컬럼": before_to_after.get(column, ""),
                }
            )
        for column in before_only_columns:
            column_rows.append({"상태": "후 파일에 컬럼 없음", "전 파일 컬럼": column, "후 파일 컬럼": ""})
        for column in after_only_columns:
            column_rows.append({"상태": "전 파일에 없던 컬럼", "전 파일 컬럼": "", "후 파일 컬럼": column})

        summary = {
            "workflow": "전/후 파일 검증",
            "before_file": str(before_path),
            "after_file": str(after_path),
            "before_sheet": before_sheet.name,
            "after_sheet": after_sheet.name,
            "compare_basis": compare_basis,
            "before_rows": len(before_frame),
            "after_rows": len(after_frame),
            "matched_column_count": len(common_columns),
            "changed_cell_count": sum(1 for row in diff_rows if row["상태"] == "값 다름"),
            "notation_only_cell_count": notation_only_count,
            "missing_row_count": sum(1 for row in row_rows if row["상태"] == "후 파일에 행 없음"),
            "added_row_count": sum(1 for row in row_rows if row["상태"] == "전 파일에 없던 행"),
            "before_only_column_count": len(before_only_columns),
            "after_only_column_count": len(after_only_columns),
            **key_review,
        }
        # CSV의 시트 이름은 파일 이름이라 달라도 알리지 않는다.
        from_workbooks = all(path.suffix.lower() != ".csv" for path in (before_path, after_path))
        sheet_notice = self._sheet_notice(before_sheet, after_sheet, from_workbooks)
        if sheet_notice:
            summary["sheet_notice"] = sheet_notice
        if renumbered_columns:
            summary["renumbered_columns"] = ", ".join(map(str, renumbered_columns))
        self._emit_progress(progress_callback, 82, "비교 결과 정리 중")
        return WorkbookDiffResult(
            before_frame=before_frame,
            after_frame=after_frame,
            diff_frame=pd.DataFrame(diff_rows),
            column_frame=pd.DataFrame(column_rows),
            row_frame=pd.DataFrame(row_rows),
            summary=summary,
            comments=comments,
            before_to_after=before_to_after,
            before_rows=before_rows,
            after_rows=after_rows,
            key_columns=resolved_key_columns,
            key_notes=key_notes,
        )

    def _name_total_rows(self, *tables: tuple[pd.Series, pd.DataFrame, pd.Series]) -> None:
        """합계 줄의 맞출 값을 '인사과 소계'처럼 줄에 적힌 글자로 바꾼다. 같은 이름이 또 나오면 차례를 붙인다."""

        def names(frame: pd.DataFrame, totals: pd.Series, whole_line: bool) -> dict[int, str]:
            found = {}
            for index in frame.index[totals]:
                texts = [display_value(value) for value in frame.loc[index].tolist()]
                label = next(position for position, text in enumerate(texts) if is_total_label(text))
                # '소계 | 인사과'처럼 부서가 뒤에 있으면 뒤의 글자까지 본다. 숫자가 든 칸은 값이라 뺀다.
                rest = [text for text in texts[label + 1 :] if whole_line and not re.search(r"\d", text)]
                found[index] = " ".join(text for text in [*texts[: label + 1], *rest] if text)
            return found

        by_label = [names(frame, totals, whole_line=False) for _keys, frame, totals in tables]
        repeated = any(len(set(found.values())) < len(found) for found in by_label)
        for (keys, frame, totals), found in zip(tables, by_label):
            seen: Counter[str] = Counter()
            for index, name in (names(frame, totals, whole_line=True) if repeated else found).items():
                seen[name] += 1
                keys[index] = name if seen[name] == 1 else f"{name} ({seen[name]}번째)"

    def _bad_key_rows(
        self,
        before_keys: pd.Series,
        after_keys: pd.Series,
        before_rows: list[int],
        after_rows: list[int],
        blank: bool | None,
    ) -> str:
        """기준값이 겹치거나(blank=False) 빈(blank=True) 행을 원본 행 번호로 적는다. None이면 둘 다, 없으면 빈 글자다."""
        parts = []
        for label, keys, rows in (("전 파일", before_keys, before_rows), ("후 파일", after_keys, after_rows)):
            empty = keys == ""
            bad = empty if blank else ~empty & keys.duplicated(keep=False)
            found = [rows[index] for index in keys.index[bad | empty if blank is None else bad]]
            if found:
                more = f" 외 {len(found) - 5}행" if len(found) > 5 else ""
                parts.append(f"{label} " + ", ".join(f"{row}행" for row in found[:5]) + more)
        return " / ".join(parts)

    def _key_notes(
        self,
        before_frame: pd.DataFrame,
        after_aligned: pd.DataFrame,
        before_keys: pd.Series,
        after_keys: pd.Series,
        key_columns: tuple[str, ...],
        before_rows: list[int],
        after_rows: list[int],
    ) -> list[dict[str, object]]:
        """적은 모양만 다른 기준값. 앞자리 0은 같은 행으로 비교했고, 공백과 하이픈은 다른 행으로 두었다."""
        before_text = build_key_series(before_frame, key_columns)
        after_text = build_key_series(after_aligned, key_columns)

        def note(status: str, pairs: list[tuple[int, int]], check: str) -> dict[str, object]:
            shown = [(before_text[left].replace("\x1f", " / "), after_text[right].replace("\x1f", " / "), left, right) for left, right in pairs[:5]]
            more = f" 외 {len(pairs) - 5}행" if len(pairs) > 5 else ""
            return {
                "구분": "기준값 표기",
                "상태": status,
                "비교 기준": ", ".join(left for left, *_rest in shown) + more,
                "컬럼명": ", ".join(key_columns),
                "전 값": ", ".join(f"'{item[0]}'" for item in shown) + more,
                "후 값": ", ".join(f"'{item[1]}'" for item in shown) + more,
                "위치": f"전 파일 {', '.join(f'{before_rows[item[2]]}행' for item in shown)}{more} / 후 파일 {', '.join(f'{after_rows[item[3]]}행' for item in shown)}{more}",
                "확인할 점": check,
            }

        notes = [
            note("공백·하이픈·대소문자만 다름", [pair], "빠진 행과 추가된 행으로 나눠 적었습니다. 같은 대상이면 기준값을 똑같이 적은 뒤 다시 비교하세요.")
            for pair in separator_twins(before_keys, after_keys).items()
        ]
        after_index = {key: index for index, key in after_keys.items() if key}
        zeros = [
            (index, after_index[key])
            for index, key in before_keys.items()
            if key in after_index and before_text[index] and before_text[index] != after_text[after_index[key]] and key.replace("\x1f", "").isdecimal()
        ]
        if zeros:
            notes.append(note("앞자리 0만 다름", zeros, f"{len(zeros)}행은 앞자리 0만 달라 같은 대상으로 보고 비교했습니다. 후 파일에서 0이 사라진 것이면 되살리세요."))
        return notes

    def _emit_progress(self, callback: ProgressCallback | None, percent: int, message: str) -> None:
        if callback is None:
            return
        callback(max(0, min(int(percent), 100)), message)

    def suggest_column_mapping(self, before_frame: pd.DataFrame, after_frame: pd.DataFrame) -> dict[str, str]:
        column_mapping = self.mapper.map_columns(list(after_frame.columns), list(before_frame.columns), threshold=0.72)
        return self._with_data_overlap_column_mapping(before_frame, after_frame, dict(column_mapping.target_to_source))

    def _table(self, sheet: SheetData, scan_rows: int | str) -> tuple[pd.DataFrame, list[int]]:
        detection = self.header_detector.detect(sheet, scan_rows=scan_rows)
        return self.header_detector.apply(sheet, detection), self.header_detector.source_rows(sheet, detection)

    def _sheet_notice(self, before_sheet: SheetData, after_sheet: SheetData, from_workbooks: bool) -> str:
        """양식이 같은 시트가 더 있을 때 무엇을 비교했는지 알리는 말. 없으면 빈 글자다."""
        left_out = [
            label + " " + ", ".join(f"'{name}'" for name in sheet.left_out_sheets)
            for label, sheet in (("전 파일", before_sheet), ("후 파일", after_sheet))
            if sheet.left_out_sheets
        ]
        if not left_out:
            # 시트가 하나씩이어도 '1월'과 '2월'이면 알린다. 엑셀이 붙인 이름(Sheet1)은 뜻이 없어 뺀다.
            given = not any(re.fullmatch(r"(?i)(?:sheet|시트)\s*\d+", sheet.name) for sheet in (before_sheet, after_sheet))
            if from_workbooks and given and numbers_differ(before_sheet.name, after_sheet.name):
                return f"시트 이름이 다릅니다(전 파일 '{before_sheet.name}', 후 파일 '{after_sheet.name}'). 같은 기간의 자료를 비교하려던 것이면 파일을 확인하세요."
            return ""
        used = (
            f"두 파일의 '{before_sheet.name}' 시트만 비교했습니다."
            if before_sheet.name == after_sheet.name
            else f"이름이 다른 시트를 비교했습니다(전 파일 '{before_sheet.name}', 후 파일 '{after_sheet.name}'). 같은 자료인지 확인하세요."
        )
        return f"{used} 비교하지 않은 시트: {' / '.join(left_out)}"

    def _choose_key_columns(
        self,
        before_frame: pd.DataFrame,
        after_frame: pd.DataFrame,
        common_columns: list[str],
    ) -> tuple[str, ...]:
        counted = [
            column
            for column in common_columns
            if counts_rows(column, before_frame[column]) and counts_rows(column, after_frame[column])
        ]
        ranks = {}
        for column in common_columns:
            name = normalize_header(column)
            rank = next((rank for rank, word in enumerate(KEY_NAME_WORDS) if word in name), None)
            if rank is not None and column not in counted and not any(word in name for word in CHANGING_NUMBER_WORDS):
                ranks[column] = rank
        for column in sorted(ranks, key=ranks.get):
            if self._is_good_key(before_frame[column], after_frame[column]):
                return (column,)
        if not common_columns:
            return ()
        candidates = self.key_recommender.recommend(
            before_frame.loc[:, common_columns],
            after_frame.loc[:, common_columns],
            limit=1,
        )
        if (candidates and candidates[0].score >= 0.62
                and candidates[0].duplicate_ratio_reference == 0
                and candidates[0].duplicate_ratio_target == 0
                and all(not build_key_series(frame, columns).eq("").any()
                        for frame, columns in ((before_frame, candidates[0].reference_columns),
                                               (after_frame, candidates[0].target_columns)))):
            return candidates[0].reference_columns
        # 다른 기준이 없고 행 수가 같으면 연번으로 맞춘다. 행 수가 다르면 번호가 밀렸을 수 있어 행 순서로 비교하고 알린다.
        if len(before_frame) == len(after_frame):
            return next(((column,) for column in counted if self._is_good_key(before_frame[column], after_frame[column])), ())
        return ()

    def _is_good_key(self, before: pd.Series, after: pd.Series) -> bool:
        before_values = before.map(lambda value: normalize_key_parts([value], "loose_numeric"))
        after_values = after.map(lambda value: normalize_key_parts([value], "loose_numeric"))
        before_non_blank = before_values[before_values != ""]
        after_non_blank = after_values[after_values != ""]
        if before_non_blank.empty or after_non_blank.empty:
            return False
        if len(before_non_blank) != len(before_values) or len(after_non_blank) != len(after_values):
            return False
        if before_non_blank.duplicated().any() or after_non_blank.duplicated().any():
            return False
        overlap = len(set(before_non_blank).intersection(set(after_non_blank)))
        return overlap / max(min(before_non_blank.nunique(), after_non_blank.nunique()), 1) >= 0.5

    def _infer_key_normalization(
        self,
        before_frame: pd.DataFrame,
        after_aligned: pd.DataFrame,
        key_columns: tuple[str, ...],
    ) -> str:
        before_text = build_key_series(before_frame, key_columns)
        after_text = build_key_series(after_aligned, key_columns)
        before_loose = build_key_series(before_frame, key_columns, normalization="loose_numeric")
        after_loose = build_key_series(after_aligned, key_columns, normalization="loose_numeric")
        exact_overlap = len(set(before_text[before_text != ""]).intersection(set(after_text[after_text != ""])))
        loose_overlap = len(set(before_loose[before_loose != ""]).intersection(set(after_loose[after_loose != ""])))
        return "loose_numeric" if loose_overlap > exact_overlap else "text"

    def _with_data_overlap_column_mapping(
        self,
        before_frame: pd.DataFrame,
        after_frame: pd.DataFrame,
        mapping: dict[str, str],
    ) -> dict[str, str]:
        before_sample = spread_sample(before_frame, COLUMN_SCORE_ROW_LIMIT)
        after_sample = spread_sample(after_frame, COLUMN_SCORE_ROW_LIMIT)
        used_after_columns = set(mapping.values())
        for before_column in before_sample.columns:
            if before_column in mapping:
                continue
            best_after_column = ""
            best_score = 0.0
            for after_column in after_sample.columns:
                if after_column in used_after_columns or names_conflict(before_column, after_column):
                    continue
                score = self._column_data_score(before_sample[before_column], after_sample[after_column])
                if score > best_score:
                    best_score = score
                    best_after_column = str(after_column)
            if best_after_column and best_score >= 0.75:
                mapping[str(before_column)] = best_after_column
                used_after_columns.add(best_after_column)
        return mapping

    def _column_data_score(self, before: pd.Series, after: pd.Series) -> float:
        before_text = before.to_frame().apply(lambda row: normalize_key_parts(row.tolist()), axis=1)
        after_text = after.to_frame().apply(lambda row: normalize_key_parts(row.tolist()), axis=1)
        before_loose = before.to_frame().apply(lambda row: normalize_key_parts(row.tolist(), "loose_numeric"), axis=1)
        after_loose = after.to_frame().apply(lambda row: normalize_key_parts(row.tolist(), "loose_numeric"), axis=1)

        before_non_blank = before_text[before_text != ""]
        after_non_blank = after_text[after_text != ""]
        before_loose_non_blank = before_loose[before_loose != ""]
        after_loose_non_blank = after_loose[after_loose != ""]
        if before_non_blank.empty or after_non_blank.empty:
            return 0.0

        exact_overlap = len(set(before_non_blank).intersection(set(after_non_blank)))
        exact_denominator = max(min(before_non_blank.nunique(), after_non_blank.nunique()), 1)
        loose_overlap = len(set(before_loose_non_blank).intersection(set(after_loose_non_blank)))
        loose_denominator = max(min(before_loose_non_blank.nunique(), after_loose_non_blank.nunique()), 1)
        overlap_ratio = max(exact_overlap / exact_denominator, (loose_overlap / loose_denominator) * 0.92)
        completeness = min(
            len(before_non_blank) / max(len(before), 1),
            len(after_non_blank) / max(len(after), 1),
        )
        uniqueness = 1 - max(duplicate_ratio(before_non_blank), duplicate_ratio(after_non_blank))
        return 0.55 * overlap_ratio + 0.20 * completeness + 0.25 * uniqueness

    def _compare_by_key(
        self,
        before_frame: pd.DataFrame,
        after_frame: pd.DataFrame,
        after_aligned: pd.DataFrame,
        before_to_after: dict[str, str],
        before_keys: pd.Series,
        after_keys: pd.Series,
        compare_columns: list[str],
        diff_rows: list[dict[str, Any]],
        row_rows: list[dict[str, Any]],
        comments: list[CellComment],
        before_rows: list[int],
        after_rows: list[int],
        progress_callback: ProgressCallback | None = None,
    ) -> int:
        before_map = {key: index for index, key in before_keys.items() if key}
        after_map = {key: index for index, key in after_keys.items() if key}
        all_keys = list(dict.fromkeys([*before_map.keys(), *after_map.keys()]))
        before_values = before_frame.loc[:, compare_columns].to_numpy(dtype=object)
        after_values = after_aligned.loc[:, compare_columns].to_numpy(dtype=object)
        notation_only_count = 0

        for key_index, key in enumerate(all_keys):
            if key_index % 1000 == 0:
                self._emit_progress(progress_callback, 58 + int(key_index / max(len(all_keys), 1) * 20), "키 기준으로 행과 셀 비교 중")
            before_index = before_map.get(key)
            after_index = after_map.get(key)
            key = key.replace("\x1f", " / ")  # 복합 키 구분 문자는 엑셀에 쓸 수 없다
            if before_index is None:
                row_rows.append({"상태": "전 파일에 없던 행", "비교 기준": key, "전 파일 행": "", "후 파일 행": after_rows[after_index]})
                after_column = str(after_frame.columns[0])
                diff_rows.append(
                    {
                        "상태": "전 파일에 없던 행",
                        "비교 기준": key,
                        "컬럼명": "",
                        "전 값": "",
                        "후 값": "",
                        "후 파일 셀": f"{after_rows[after_index]}행",
                    }
                )
                self._append_comment(
                    comments,
                    CellComment(
                        row_index=int(after_index),
                        column_name=after_column,
                        message="전 파일에 없던 행입니다.",
                        fill="BFDBFE",
                    ),
                )
                continue
            if after_index is None:
                row_rows.append({"상태": "후 파일에 행 없음", "비교 기준": key, "전 파일 행": before_rows[before_index], "후 파일 행": ""})
                diff_rows.append(
                    {
                        "상태": "후 파일에 행 없음",
                        "비교 기준": key,
                        "컬럼명": "",
                        "전 값": "",
                        "후 값": "",
                        "후 파일 셀": "",
                    }
                )
                continue
            row_rows.append(
                {"상태": "양쪽 모두 있음", "비교 기준": key, "전 파일 행": before_rows[before_index], "후 파일 행": after_rows[after_index]}
            )
            notation_only_count += self._compare_cells(
                before_values,
                after_values,
                before_to_after,
                int(before_index),
                int(after_index),
                key,
                compare_columns,
                diff_rows,
                comments,
                after_rows,
            )
        return notation_only_count

    def _compare_by_position(
        self,
        before_frame: pd.DataFrame,
        after_frame: pd.DataFrame,
        after_aligned: pd.DataFrame,
        before_to_after: dict[str, str],
        compare_columns: list[str],
        diff_rows: list[dict[str, Any]],
        row_rows: list[dict[str, Any]],
        comments: list[CellComment],
        before_rows: list[int],
        after_rows: list[int],
        progress_callback: ProgressCallback | None = None,
    ) -> int:
        max_rows = max(len(before_frame), len(after_frame))
        notation_only_count = 0
        before_values = before_frame.loc[:, compare_columns].to_numpy(dtype=object)
        after_values = after_aligned.loc[:, compare_columns].to_numpy(dtype=object)
        for index in range(max_rows):
            if index % 1000 == 0:
                self._emit_progress(progress_callback, 58 + int(index / max(max_rows, 1) * 20), "행 순서 기준으로 셀 비교 중")
            before_row = before_rows[index] if index < len(before_rows) else ""
            after_row = after_rows[index] if index < len(after_rows) else ""
            key = f"{after_row or before_row}행"
            if index >= len(before_frame):
                row_rows.append({"상태": "전 파일에 없던 행", "비교 기준": key, "전 파일 행": "", "후 파일 행": after_row})
                after_column = str(after_frame.columns[0])
                diff_rows.append(
                    {
                        "상태": "전 파일에 없던 행",
                        "비교 기준": key,
                        "컬럼명": "",
                        "전 값": "",
                        "후 값": "",
                        "후 파일 셀": f"{after_row}행",
                    }
                )
                self._append_comment(
                    comments,
                    CellComment(
                        row_index=index,
                        column_name=after_column,
                        message="전 파일에 없던 행입니다.",
                        fill="BFDBFE",
                    ),
                )
                continue
            if index >= len(after_frame):
                row_rows.append({"상태": "후 파일에 행 없음", "비교 기준": key, "전 파일 행": before_row, "후 파일 행": ""})
                diff_rows.append(
                    {
                        "상태": "후 파일에 행 없음",
                        "비교 기준": key,
                        "컬럼명": "",
                        "전 값": "",
                        "후 값": "",
                        "후 파일 셀": "",
                    }
                )
                continue
            row_rows.append({"상태": "양쪽 모두 있음", "비교 기준": key, "전 파일 행": before_row, "후 파일 행": after_row})
            notation_only_count += self._compare_cells(
                before_values,
                after_values,
                before_to_after,
                index,
                index,
                key,
                compare_columns,
                diff_rows,
                comments,
                after_rows,
            )
        return notation_only_count

    def _compare_cells(
        self,
        before_values: Any,
        after_values: Any,
        before_to_after: dict[str, str],
        before_index: int,
        after_index: int,
        key: str,
        compare_columns: list[str],
        diff_rows: list[dict[str, Any]],
        comments: list[CellComment],
        after_rows: list[int],
    ) -> int:
        """다른 칸을 적고, 값은 같은데 표기만 다른 칸의 수를 돌려준다."""
        notation_only_count = 0
        for column_index, column in enumerate(compare_columns):
            before_value = before_values[before_index, column_index]
            after_value = after_values[after_index, column_index]
            before_text = display_value(before_value)
            after_text = display_value(after_value)
            if before_text == after_text:
                continue
            if only_notation_differs(before_value, after_value):
                notation_only_count += 1
                continue
            after_column = before_to_after.get(column, column)
            cell_address = f"{after_rows[after_index]}행 {after_column} 열"
            diff_rows.append(
                {
                    "상태": "값 다름",
                    "비교 기준": key,
                    "컬럼명": column,
                    "전 값": before_text,
                    "후 값": after_text,
                    "후 파일 셀": cell_address,
                }
            )
            self._append_comment(
                comments,
                CellComment(
                    row_index=after_index,
                    column_name=after_column,
                    message=f"전 값: {before_text}\n후 값: {after_text}",
                ),
            )
        return notation_only_count

    def _append_comment(self, comments: list[CellComment], comment: CellComment) -> None:
        if len(comments) >= MAX_DIFF_COMMENT_COUNT:
            return
        comments.append(comment)


class WorkbookDiffReportWriter:
    ADDED_ROW_FILL = "BFDBFE"
    MISSING_ROW_FILL = "FECACA"

    def write_xlsx(self, result: WorkbookDiffResult, path: str | Path) -> Path:
        output_path = Path(path)
        sources = [result.summary[name] for name in ("before_file", "after_file") if result.summary.get(name)]
        with workbook_writer(output_path, sources) as writer:
            write_frame(writer, self._annotated_after_frame(result), "후파일_메모")
            write_frame(writer, self._review_frame(result), "확인사항")
            self._apply_comments(writer.book, result)
            self._apply_row_highlights(writer.book, result)
            self._style_workbook(writer.book)
        return output_path

    def _annotated_after_frame(self, result: WorkbookDiffResult) -> pd.DataFrame:
        display_columns = list(result.after_frame.columns) or list(result.before_frame.columns)
        annotated = result.after_frame.loc[:, display_columns].copy() if display_columns else result.after_frame.copy()
        missing_rows = self._missing_row_records(result, display_columns)
        if not missing_rows:
            return annotated
        return pd.concat([annotated, pd.DataFrame(missing_rows, columns=display_columns)], ignore_index=True)

    def _missing_row_records(self, result: WorkbookDiffResult, display_columns: list[str]) -> list[dict[str, object]]:
        if result.before_frame.empty or result.row_frame.empty:
            return []

        missing = result.row_frame[result.row_frame["상태"] == "후 파일에 행 없음"]
        if missing.empty:
            return []

        after_to_before = {after_column: before_column for before_column, after_column in result.before_to_after.items()}
        before_index_by_row = {row: index for index, row in enumerate(result.before_rows)}
        rows: list[dict[str, object]] = []
        for before_row in missing["전 파일 행"]:
            before_index = before_index_by_row[before_row]
            row: dict[str, object] = {}
            for display_column in display_columns:
                before_column = after_to_before.get(
                    display_column,
                    display_column if display_column in result.before_frame.columns else "",
                )
                row[display_column] = result.before_frame.at[before_index, before_column] if before_column else ""
            rows.append(row)
        return rows

    def _review_frame(self, result: WorkbookDiffResult) -> pd.DataFrame:
        rows: list[dict[str, object]] = []
        columns = ["구분", "상태", "비교 기준", "컬럼명", "전 값", "후 값", "위치", "확인할 점"]
        if result.summary.get("sheet_notice"):
            rows.append(
                {
                    "구분": "비교하지 않은 시트",
                    "상태": "확인 필요",
                    "확인할 점": f"{result.summary['sheet_notice']}. 나머지 시트도 비교하려면 시트마다 파일로 나눠 다시 검증하세요.",
                }
            )

        rows.extend(result.key_notes)

        for _, diff_row in result.diff_frame.iterrows():
            if not str(diff_row.get("컬럼명", "") or "").strip():
                continue
            rows.append(
                {
                    "구분": "값 변경",
                    "상태": diff_row.get("상태", ""),
                    "비교 기준": diff_row.get("비교 기준", ""),
                    "컬럼명": diff_row.get("컬럼명", ""),
                    "전 값": diff_row.get("전 값", ""),
                    "후 값": diff_row.get("후 값", ""),
                    "위치": f"후 파일 {diff_row.get('후 파일 셀', '')}",
                    "확인할 점": "첫 시트의 색칠된 셀 메모를 확인하세요.",
                }
            )

        before_index_by_row = {row: index for index, row in enumerate(result.before_rows)}
        after_index_by_row = {row: index for index, row in enumerate(result.after_rows)}
        for _, row_diff in result.row_frame.iterrows():
            status = str(row_diff.get("상태", ""))
            if status == "양쪽 모두 있음":
                continue
            if status == "후 파일에 행 없음":
                detail = {"전 값": self._row_detail(result.before_frame, before_index_by_row[row_diff["전 파일 행"]]), "후 값": ""}
                place = f"전 파일 {row_diff['전 파일 행']}행"
                check = "전 파일에만 있는 행입니다. 빠진 것인지 확인하세요."
            else:
                detail = {"전 값": "", "후 값": self._row_detail(result.after_frame, after_index_by_row[row_diff["후 파일 행"]])}
                place = f"후 파일 {row_diff['후 파일 행']}행"
                check = "후 파일에만 있는 행입니다. 새로 추가된 것이 맞는지 확인하세요."
            rows.append(
                {
                    "구분": "행 추가/누락",
                    "상태": status,
                    "비교 기준": row_diff.get("비교 기준", ""),
                    "컬럼명": "",
                    **detail,
                    "위치": place,
                    "확인할 점": check,
                }
            )

        for _, column_diff in result.column_frame.iterrows():
            linked = column_diff.get("상태", "") == "양쪽 모두 있음"
            if linked and column_diff.get("전 파일 컬럼", "") == column_diff.get("후 파일 컬럼", ""):
                continue
            rows.append(
                {
                    "구분": "컬럼 연결" if linked else "컬럼 변경",
                    "상태": column_diff.get("상태", ""),
                    "비교 기준": "",
                    "컬럼명": f"{column_diff.get('전 파일 컬럼', '')} / {column_diff.get('후 파일 컬럼', '')}",
                    "전 값": "",
                    "후 값": "",
                    "위치": "",
                    "확인할 점": "이름이 다른 두 컬럼을 같은 것으로 보고 비교했습니다. 맞는지 확인하세요."
                    if linked
                    else "컬럼명이 바뀐 것인지, 실제로 추가/삭제된 것인지 확인하세요.",
                }
            )

        if result.summary.get("comparison_warning"):
            rows.append(
                {
                    "구분": "비교 기준 주의",
                    "상태": "행 순서 비교",
                    "비교 기준": "",
                    "컬럼명": "",
                    "전 값": "",
                    "후 값": "",
                    "위치": "",
                    "확인할 점": result.summary["comparison_warning"],
                }
            )

        for key, value in result.summary.items():
            rows.append(
                {
                    "구분": "점검 요약",
                    "상태": SUMMARY_LABELS.get(key, key),
                    "비교 기준": "",
                    "컬럼명": "",
                    "전 값": "",
                    "후 값": Path(value).name if key in {"before_file", "after_file"} else value,
                    "위치": "",
                    "확인할 점": "",
                }
            )

        if not rows:
            rows.append(
                {
                    "구분": "확인",
                    "상태": "차이 없음",
                    "비교 기준": "",
                    "컬럼명": "",
                    "전 값": "",
                    "후 값": "",
                    "위치": "",
                    "확인할 점": "첫 시트를 확인하세요.",
                }
            )
        return pd.DataFrame(rows, columns=columns)

    def _row_detail(self, frame: pd.DataFrame, index: int) -> str:
        parts = [f"{column}={text}" for column, value in frame.loc[index].items() if (text := display_value(value))]
        detail = "; ".join(parts)
        if len(detail) <= CELL_TEXT_LIMIT:
            return detail
        return detail[:CELL_TEXT_LIMIT] + " (뒤쪽은 줄임. 원본 파일에서 확인하세요.)"

    def _guide_frame(self, result: WorkbookDiffResult) -> pd.DataFrame:
        return pd.DataFrame(
            [
                {
                    "먼저 볼 내용": "변경 표시된 후 파일",
                    "현재 결과": f"{result.summary.get('changed_cell_count', 0)}개 셀 변경",
                    "바로 할 일": "첫 번째 `후파일_메모` 시트에서 색칠된 셀과 메모를 확인하세요.",
                    "관련 시트": "후파일_메모",
                },
                {
                    "먼저 볼 내용": "비교 기준",
                    "현재 결과": result.summary.get("compare_basis", ""),
                    "바로 할 일": "기준열 자동 추천이 맞는지 확인하세요.",
                    "관련 시트": "점검요약",
                },
                {
                    "먼저 볼 내용": "행 추가/누락",
                    "현재 결과": f"{result.summary.get('missing_row_count', 0) + result.summary.get('added_row_count', 0)}건",
                    "바로 할 일": "후 파일에 새로 생기거나 빠진 행을 확인하세요. 빠진 행의 원본 내용은 `빠진행` 시트에 있습니다.",
                    "관련 시트": "행비교, 빠진행",
                },
                {
                    "먼저 볼 내용": "컬럼 추가/누락",
                    "현재 결과": f"{result.summary.get('before_only_column_count', 0) + result.summary.get('after_only_column_count', 0)}건",
                    "바로 할 일": "전/후 파일의 컬럼 구성이 달라진 부분을 확인하세요.",
                    "관련 시트": "컬럼비교",
                },
            ]
        )

    def _frame_or_empty(self, frame: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
        if frame.empty:
            return pd.DataFrame(columns=columns)
        return frame

    def _apply_comments(self, workbook, result: WorkbookDiffResult) -> None:
        if "후파일_메모" not in workbook.sheetnames:
            return
        sheet = workbook["후파일_메모"]
        column_positions = {cell.value: cell.column for cell in sheet[1]}
        remaining_marks = self._initial_mark_budget(sheet)
        for comment in result.comments:
            if remaining_marks == 0:
                return
            column = column_positions.get(comment.column_name)
            if not column:
                continue
            cell = sheet.cell(row=comment.row_index + 2, column=column)
            cell.comment = make_comment(comment.message)
            cell.fill = PatternFill("solid", fgColor=comment.fill)
            remaining_marks = self._decrement_mark_budget(remaining_marks)

    def _apply_row_highlights(self, workbook, result: WorkbookDiffResult) -> None:
        if "후파일_메모" not in workbook.sheetnames:
            return
        sheet = workbook["후파일_메모"]
        data_column_count = sheet.max_column
        remaining_marks = self._initial_mark_budget(sheet)
        after_index_by_row = {row: index for index, row in enumerate(result.after_rows)}

        for _, row_diff in result.row_frame.iterrows():
            status = str(row_diff.get("상태", ""))
            if status != "전 파일에 없던 행":
                continue
            self._mark_row(
                sheet,
                after_index_by_row[row_diff["후 파일 행"]] + 2,
                1 if remaining_marks == 0 else data_column_count,  # 표시할 칸이 너무 많으면 첫 칸만 칠한다.
                self.ADDED_ROW_FILL,
                "전 파일에 없던 행입니다. 후 파일에서 새로 추가된 행인지 확인하세요.",
            )
            remaining_marks = self._decrement_mark_budget(remaining_marks, data_column_count)

        appended_row_number = len(result.after_frame) + 2
        for _, row_diff in result.row_frame.iterrows():
            status = str(row_diff.get("상태", ""))
            if status != "후 파일에 행 없음":
                continue
            self._mark_row(
                sheet,
                appended_row_number,
                1 if remaining_marks == 0 else data_column_count,
                self.MISSING_ROW_FILL,
                "후 파일에서 사라진 행입니다. 전 파일에는 있었지만 후 파일에는 없습니다.",
                strikethrough=True,
            )
            remaining_marks = self._decrement_mark_budget(remaining_marks, data_column_count)
            appended_row_number += 1

    def _mark_row(
        self,
        sheet,
        row_number: int,
        column_count: int,
        fill: str,
        message: str,
        strikethrough: bool = False,
    ) -> None:
        row_fill = PatternFill("solid", fgColor=fill)
        strike_font = Font(strike=True) if strikethrough else None
        for column_number in range(1, column_count + 1):
            cell = sheet.cell(row=row_number, column=column_number)
            cell.fill = row_fill
            if strike_font is not None:
                cell.font = strike_font
        first_cell = sheet.cell(row=row_number, column=1)
        if first_cell.comment is None:
            first_cell.comment = make_comment(message)

    def _initial_mark_budget(self, sheet) -> int | None:
        cell_count = sheet.max_row * max(sheet.max_column, 1)
        return LARGE_DIFF_MARK_CELL_LIMIT if cell_count > LARGE_DIFF_MARK_CELL_LIMIT else None

    def _decrement_mark_budget(self, remaining_marks: int | None, used_cells: int = 1) -> int | None:
        if remaining_marks is None:
            return None
        return max(remaining_marks - used_cells, 0)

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
                    max_length = max(max_length, min(len(value), 48))
                sheet.column_dimensions[column_letter].width = max(10, min(max_length + 2, 50))


def write_batch_diffs(
    pairs: list[tuple[str | Path, str | Path]],
    output_dir: str | Path,
    column_mapping_override: dict[str, str] | None = None,
    replace_column_mapping: bool = False,
    key_columns: tuple[str, ...] | None = None,
    progress_callback: ProgressCallback | None = None,
    notices: list[str] | None = None,
) -> list[Path]:
    """Write one diff workbook per explicit file pair without replacing existing files.

    notices를 주면 비교하지 않은 시트가 있는 쌍을 알리는 말을 넣는다.
    """
    if not pairs:
        raise ValueError("검증할 파일 쌍이 없습니다.")
    destination = Path(output_dir)
    destination.mkdir(parents=True, exist_ok=True)
    outputs: list[Path] = []
    failed: list[str] = []
    count = len(pairs)
    for index, (before_file, after_file) in enumerate(pairs):
        before_path = Path(before_file)
        after_path = Path(after_file)

        def pair_progress(percent: int, message: str, index: int = index) -> None:
            if progress_callback is not None:
                progress_callback(int((index + percent / 100) / count * 100), f"{index + 1}/{count} {message}")

        pair_progress(0, f"{before_path.name} / {after_path.name} 시작")
        try:
            result = WorkbookDiffEngine().compare_files(
                before_path,
                after_path,
                column_mapping_override=column_mapping_override,
                replace_column_mapping=replace_column_mapping,
                key_columns=key_columns,
                progress_callback=pair_progress,
            )
            if result.summary.get("comparison_warning"):
                raise ValueError("고유한 비교 기준열이 없습니다. 기준열을 직접 선택하세요.")
        except (OSError, ValueError) as exc:
            # 한 쌍이 안 되어도 나머지는 비교하고, 하지 못한 쌍을 함께 알린다.
            failed.append(f"- {before_path.name} / {after_path.name}: {exc}")
            continue
        if notices is not None and result.summary.get("sheet_notice"):
            notices.append(f"- {before_path.name} / {after_path.name}: {result.summary['sheet_notice']}")
        stem = f"{index + 1:02d}_{before_path.stem}_대_{after_path.stem}_검증"
        output = destination / f"{stem}.xlsx"
        suffix = 2
        while output.exists():
            output = destination / f"{stem}_{suffix}.xlsx"
            suffix += 1
        pair_progress(85, f"{output.name} 저장 중")
        WorkbookDiffReportWriter().write_xlsx(result, output)
        outputs.append(output)
        pair_progress(100, f"{output.name} 완료")
    if failed and (not outputs or notices is None):
        done = f"\n나머지 {len(outputs)}쌍의 결과는 저장했습니다: {destination}" if outputs else ""
        raise ValueError("비교하지 못한 파일 쌍이 있습니다.\n" + "\n".join(failed) + done)
    if failed:
        notices[:0] = [f"비교하지 못한 파일 쌍이 {len(failed)}개 있습니다. 아래 이유를 고친 뒤 그 쌍만 다시 비교하세요.\n" + "\n".join(failed)]
    return outputs
