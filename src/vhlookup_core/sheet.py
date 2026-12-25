from __future__ import annotations

from dataclasses import replace
from typing import Iterable, Mapping

from vhlookup_core.header import HeaderDetector
from vhlookup_core.models import SheetData, SheetProfile, ValidationIssue, WorkbookSource
from vhlookup_core.normalization import display_value, is_blank, normalize_header


# 화면의 미리보기는 앞 250행만 읽는다. 같은 만큼만 세어야 미리보기와 실행이 같은 시트를 고른다.
PROFILE_ROW_LIMIT = 200

# 이 도구가 결과 파일에 덧붙이는 설명 시트와 그 첫 열 이름. 결과 파일을 다시 읽을 때 자료로 고르지 않는다.
NOTE_SHEETS = {"확인사항": {"구분", "항목"}, "마스킹내역": {"행 번호"}}


def data_sheets(source: WorkbookSource) -> tuple[SheetData, ...]:
    """설명 시트를 뺀 시트. 설명 시트뿐이면 모두 돌려준다."""

    def is_note(sheet: SheetData) -> bool:
        return not sheet.frame.empty and display_value(sheet.frame.iloc[0, 0]) in NOTE_SHEETS.get(sheet.name, ())

    return tuple(sheet for sheet in source.sheets if not is_note(sheet)) or source.sheets


class SheetDetector:
    def __init__(self, header_detector: HeaderDetector | None = None) -> None:
        self.header_detector = header_detector or HeaderDetector()

    def profile(self, sheet: SheetData) -> SheetProfile:
        frame = sheet.frame
        head = frame.iloc[:PROFILE_ROW_LIMIT]
        non_empty = int(head.map(lambda value: not is_blank(value)).sum().sum()) if not head.empty else 0
        detection = self.header_detector.detect(sheet)
        return SheetProfile(
            sheet_name=sheet.name,
            row_count=len(frame.index),
            column_count=len(frame.columns),
            non_empty_cells=non_empty,
            header_confidence=detection.confidence,
        )

    def select(self, source: WorkbookSource, prefer: Iterable[str] = ()) -> SheetData:
        """표가 가장 뚜렷한 시트를 고른다. 양식이 같은 시트가 여럿이면 prefer에 먼저 적힌 이름을 고른다."""
        return self.pick(self.same_form_sheets(source), prefer)

    def pick(self, choices: list[SheetData], prefer: Iterable[str] = ()) -> SheetData:
        by_name = {sheet.name: sheet for sheet in choices}
        chosen = next((by_name[name] for name in prefer if name in by_name), choices[0])
        return replace(chosen, left_out_sheets=tuple(name for name in by_name if name != chosen.name))

    def same_form_sheets(self, source: WorkbookSource) -> list[SheetData]:
        """표가 가장 뚜렷한 시트와, 그 시트와 열 이름이 거의 같은 시트들. '1월'과 '2월'처럼 양식이 되풀이되는 경우다."""
        if not source.sheets:
            raise ValueError(f"No sheets found in {source.path}")
        sheets = data_sheets(source)
        if len(sheets) == 1:
            return list(sheets)
        profiles = [(self.profile(sheet), sheet) for sheet in sheets]
        profiles.sort(key=lambda pair: (pair[0].header_confidence, pair[0].non_empty_cells), reverse=True)
        best = self._titles(profiles[0][1])
        return [profiles[0][1], *(sheet for _profile, sheet in profiles[1:] if self._same_form(best, self._titles(sheet)))]

    def _titles(self, sheet: SheetData) -> set[str]:
        return {title for title in map(normalize_header, self.header_detector.detect(sheet).headers) if title and not title.startswith("column")}

    def _same_form(self, left: set[str], right: set[str]) -> bool:
        return len(left & right) >= max(2, 0.6 * max(len(left), len(right)))


def left_out_message(sheet: SheetData, file_name: str = "") -> str:
    """양식이 같은 시트를 쓰지 않았을 때 알리는 말. 그런 시트가 없으면 빈 글자다."""
    if not sheet.left_out_sheets:
        return ""
    names = ", ".join(f"'{name}'" for name in sheet.left_out_sheets[:5])
    more = f" 외 {len(sheet.left_out_sheets) - 5}개" if len(sheet.left_out_sheets) > 5 else ""
    subject = f"{file_name}: " if file_name else ""
    return (
        f"{subject}'{sheet.name}' 시트만 사용했습니다. 양식이 같은 {names}{more} 시트는 넣지 않았습니다. "
        "모두 쓰려면 '여러 시트 합치기'로 먼저 합치세요."
    )


def left_out_issues(metadata: Mapping[str, object]) -> list[ValidationIssue]:
    """load_table()의 metadata에 넣지 않은 시트가 있으면 확인사항으로 바꾼다."""
    message = str(metadata.get("left_out_message") or "")
    if not message:
        return []
    return [
        ValidationIssue(
            issue_type="sheet_left_out",
            message=message,
            file_name=str(metadata.get("file_name") or ""),
            sheet_name=str(metadata.get("sheet_name") or ""),
        )
    ]
