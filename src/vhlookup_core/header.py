from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, replace
from typing import Sequence

import pandas as pd

from vhlookup_core.models import HeaderDetectionResult, SheetData
from vhlookup_core.normalization import display_value, is_blank, normalize_header


HEADER_KEYWORDS = {
    "사번",
    "직원번호",
    "직원명",
    "성명",
    "이름",
    "부서",
    "소속",
    "직급",
    "직위",
    "일자",
    "날짜",
    "금액",
    "수량",
    "단가",
    "예산과목",
    "사업명",
    "학교명",
    "학교코드",
    "기관명",
    "기관코드",
    "담당자",
    "현원",
    "연락처",
    "휴대폰",
    "이메일",
    "제출일",
    "지급월",
    "이수여부",
    "교육명",
    "주소",
    "구분",
    "항목",
    "월",
    "분기",
    "id",
    "name",
    "date",
    "amount",
    "department",
    "position",
}


_COMMON_LABELS = {"번호", "연번", "순번", "제목", "내용", "비고", "메모"}
_VALUE_LIKE_RE = re.compile(r"\d")
_PERIOD_LABEL_RE = re.compile(r"\d\s*(월|분기|반기|차|년|년도|호|급|회|주)")
NO_TITLE_WARNING = "제목 줄이 보이지 않아 표의 첫 줄을 제목으로 썼습니다. 맞는지 확인하세요."
# 표 위에 적는 말. '담당: 총무과', '(단위: 천원)'
_NOTE_RE = re.compile(r"(?:단위|담당|작성|기준|문의|출처|부서|기관|제출|기간|일시|일자)[^:：]*[:：]")
# 제목일 수 없는 값. 금액, 날짜, 'A-052' 같은 번호. 2025처럼 연도로 읽히는 수는 제목일 수 있어 뺀다.
_DATA_VALUE_RE = re.compile(r"(?!(?:19|20)\d\d$)(?:[-+]?[\d,]+(?:\.\d+)?%?|\d{4}-\d\d-\d\d.*|[A-Za-z]{0,4}[-_]?\d[\d-]*)")


@dataclass(frozen=True)
class _Candidate:
    row_index: int
    row_count: int
    headers: tuple[str, ...]
    score: float
    warnings: tuple[str, ...]


class HeaderDetector:
    def detect(
        self,
        sheet: SheetData,
        scan_rows: int | str = 30,
    ) -> HeaderDetectionResult:
        frame = sheet.frame
        if frame.empty:
            return HeaderDetectionResult(
                sheet_name=sheet.name,
                header_row_index=0,
                header_row_count=1,
                data_start_row_index=1,
                headers=(),
                confidence=0.0,
                warnings=("빈 시트입니다.",),
            )

        row_limit = len(frame.index) if scan_rows == "all" else min(int(scan_rows), len(frame.index))
        texts = [[display_value(value) for value in row] for row in frame.iloc[: row_limit + 23].values.tolist()]
        candidates: list[_Candidate] = []
        merged_lines: list[_Candidate] = []
        for row_index in range(row_limit):
            single = self._score_single(frame, row_index)
            if single is not None:
                candidates.append(single)
            if row_index + 1 < row_limit:
                pair = self._score_two_line(frame, row_index)
                if pair is not None:
                    candidates.append(pair)
            for line_count in (2, 3):
                merged = self._score_merged_lines(frame, texts, row_index, line_count) if row_index + line_count <= row_limit else None
                if merged is not None:
                    merged_lines.append(merged)
        candidates.extend(merged_lines)

        if not candidates:
            return self._detect_one_column(sheet, row_limit)

        best = self._header_above_data(texts, max(candidates, key=lambda item: item.score), candidates)
        # 고른 줄이 세로로 합친 제목의 한 줄이면 그 제목 전체를 쓴다. 한 줄만 쓰면 사번이나 항목 이름이 빠진다.
        best = max(
            (
                item
                for item in merged_lines
                if item.row_index < best.row_index + best.row_count and best.row_index < item.row_index + item.row_count
            ),
            key=lambda item: item.row_count,
            default=best,
        )
        confidence = max(0.0, min(1.0, best.score))
        warnings = list(best.warnings)
        if confidence < 0.55:
            warnings.append("헤더 자동탐지 신뢰도가 낮습니다. 수동 확인이 필요합니다.")

        return HeaderDetectionResult(
            sheet_name=sheet.name,
            header_row_index=best.row_index,
            header_row_count=best.row_count,
            data_start_row_index=best.row_index + best.row_count,
            headers=best.headers,
            confidence=confidence,
            warnings=tuple(warnings),
        )

    def _header_above_data(self, texts: list[list[str]], best: _Candidate, candidates: list[_Candidate]) -> _Candidate:
        """점수가 가장 높은 줄이 자료 행으로 보이면 그 위의 제목 줄을 쓴다. 자료 행을 제목으로 잡으면 그 위의 사람이 모두 사라진다."""
        filled, known = self._label_counts(best)
        is_data = any(self._data_ratio(texts, line) for line in range(best.row_index, best.row_index + best.row_count))
        if known and not is_data:
            return best
        least = filled // 2 + 1 if is_data else filled
        above = [item for item in candidates if item.row_index < best.row_index and self._label_counts(item)[0] >= least]
        # 제목과 같은 글자가 아래에 하나쯤 나올 수 있어, 위의 줄은 절반까지는 제목으로 본다.
        titles = [
            item
            for item in above
            if self._data_ratio(texts, item.row_index) <= 0.5
            and (is_data or not any(_NOTE_RE.search(value) for value in item.headers))
        ]
        if titles:
            # 자료가 처음 나오는 줄보다 위에서 고른다. 점수가 비슷하면 먼저 나온 줄이 제목이다.
            start = titles[0].row_index
            data_start = next((line for line in range(start, best.row_index + 1) if self._data_ratio(texts, line) > 0.5), best.row_index)
            titles = [item for item in titles if item.row_index < data_start] or titles
            top_score = max(item.score for item in titles)
            found = next(item for item in titles if item.score >= top_score - 0.05)
        elif above and is_data:
            found = min(above, key=lambda item: (item.row_index, item.row_count))
        else:
            found = best
        # '구분 | 1 | 2 | 3'처럼 숫자가 제목인 줄은 위의 줄보다 아는 이름이 많다.
        if known > self._label_counts(found)[1]:
            return best
        if is_data and not titles and not self._label_counts(found)[1]:
            return replace(found, warnings=(*found.warnings, NO_TITLE_WARNING))
        return found

    def _label_counts(self, candidate: _Candidate) -> tuple[int, int]:
        """제목 칸이 몇 개 차 있고 그중 아는 열 이름이 몇 개인지. 긴 문장에 우연히 든 '월', 'id'는 세지 않는다."""
        names = [normalize_header(value) for value in candidate.headers if not value.startswith("Column ")]
        known = [
            name
            for name in names
            if len(name) <= 10
            and any(name.endswith(word) or (len(word) > 2 and name.startswith(word)) for word in HEADER_KEYWORDS | _COMMON_LABELS)
        ]
        return len(names), len(known)

    def _data_ratio(self, texts: list[list[str]], row_index: int) -> float:
        """자료 행으로 볼 근거. 금액이나 날짜가 있으면 1, 아니면 같은 열 아래에 같은 값이 또 나오는 칸의 비율이다."""
        values = texts[row_index]
        data_like = [value for value in values if _DATA_VALUE_RE.fullmatch(value)]
        # 'Q1', 'Q2'처럼 같은 글자에 번호만 다른 것이 나란하면 설문 문항 같은 제목이다.
        codes = [value.rstrip("0123456789-_") for value in data_like if value[0].isalpha()]
        if len(data_like) > sum(codes.count(code) > 1 for code in codes):
            return 1.0
        following = [row for row in texts[row_index + 1 : row_index + 21] if row != values]
        below = [{row[index] for row in following} for index in range(len(values))]
        repeated = [value in found for value, found in zip(values, below) if value]
        return sum(repeated) / max(len(repeated), 1)

    def _detect_one_column(self, sheet: SheetData, row_limit: int) -> HeaderDetectionResult:
        """줄마다 값이 하나뿐인 명단. 값이 있는 첫 줄을 열 이름으로 삼아, 제목이 없는 명단에서도 첫 사람이 사라지지 않게 한다."""
        rows = [[display_value(value) for value in sheet.frame.iloc[index].tolist()] for index in range(row_limit)]
        filled = [(index, "".join(values)) for index, values in enumerate(rows) if any(values)]
        row_index, title = filled[0] if filled else (0, "")
        if " " in title:
            # "2026년 12월 교육 대상자" 같은 문서 제목이면 바로 아래에서 열 이름을 찾는다.
            row_index = next((index for index, text in filled[1:6] if normalize_header(text) in HEADER_KEYWORDS), row_index)
        return HeaderDetectionResult(
            sheet_name=sheet.name,
            header_row_index=row_index,
            header_row_count=1,
            data_start_row_index=row_index + 1,
            headers=tuple(unique_headers(rows[row_index] if rows else [])),
            confidence=0.0,
            warnings=("값이 하나뿐인 줄만 있어 첫 줄을 열 이름으로 보았습니다. 맞는지 확인하세요.",),
        )

    def apply(self, sheet: SheetData, detection: HeaderDetectionResult) -> pd.DataFrame:
        return self._data_rows(sheet, detection).reset_index(drop=True)

    def source_rows(self, sheet: SheetData, detection: HeaderDetectionResult) -> list[int]:
        """apply()가 돌려주는 행이 원본 엑셀에서 몇 행이었는지. 제목 줄과 빈 줄 때문에 순번과 다를 수 있다."""
        return [int(position) + 1 for position in self._data_rows(sheet, detection).index]

    def _data_rows(self, sheet: SheetData, detection: HeaderDetectionResult) -> pd.DataFrame:
        data = sheet.frame.iloc[detection.data_start_row_index :]
        headers = list(detection.headers)
        # 제목이 비어 있어도 값이 있는 오른쪽 열은 버리지 않는다.
        positions = list(range(min(len(headers), data.shape[1])))
        for position in range(len(headers), data.shape[1]):
            if data.iloc[:, position].map(is_blank).all():
                continue
            name = f"Column {position + 1}"
            while name in headers:
                name += "_"
            headers.append(name)
            positions.append(position)
        data = data.iloc[:, positions].copy()
        data.columns = headers
        return data.dropna(how="all")

    def _score_single(self, frame: pd.DataFrame, row_index: int) -> _Candidate | None:
        values = trim_trailing_blanks([display_value(value) for value in frame.iloc[row_index].tolist()])
        non_empty = [value for value in values if value]
        if len(non_empty) < 2:
            return None
        row_width = max(1, len(values))
        fill_ratio = len(non_empty) / row_width
        avg_length = sum(len(value) for value in non_empty) / len(non_empty)
        keyword_ratio = self._keyword_ratio(non_empty)
        next_data_score = self._next_rows_data_score(frame, row_index + 1, len(values))
        title_penalty = 0.25 if avg_length > 28 and fill_ratio < 0.45 else 0.0
        sparse_penalty = 0.15 if fill_ratio < 0.25 else 0.0
        duplicate_penalty = self._duplicate_penalty(non_empty)
        note_penalty = 0.2 if any(_NOTE_RE.search(value) for value in non_empty) else 0.0
        score = (
            0.28 * min(fill_ratio * 1.8, 1.0)
            + 0.34 * keyword_ratio
            + 0.28 * next_data_score
            + 0.10 * min(len(non_empty) / 5, 1.0)
            - title_penalty
            - sparse_penalty
            - duplicate_penalty
            - note_penalty
        )
        headers = unique_headers(values)
        warnings = ("중복 컬럼명이 있어 자동 구분명을 부여했습니다.",) if duplicate_penalty else ()
        return _Candidate(row_index, 1, tuple(headers), score, warnings)

    def _score_two_line(self, frame: pd.DataFrame, row_index: int) -> _Candidate | None:
        top = [display_value(value) for value in frame.iloc[row_index].tolist()]
        bottom = [display_value(value) for value in frame.iloc[row_index + 1].tolist()]
        bottom_non_empty = [value for value in bottom if value]
        if len(bottom_non_empty) < 2:
            return None
        top_non_empty = [value for value in top if value]
        if not top_non_empty:
            return None
        top_unique_count = len({normalize_header(value) for value in top_non_empty})
        if len(top_non_empty) == 1 and top_unique_count == 1:
            return None
        bottom_is_whole = len({normalize_header(value) for value in bottom_non_empty}) == len(bottom_non_empty)
        if bottom_is_whole and any(_NOTE_RE.search(value) or _DATA_VALUE_RE.fullmatch(value) for value in top_non_empty):
            return None  # '담당: 총무과 | 작성일: …'은 묶음 제목이 아니라 표 위에 적은 말이다.
        has_grouping_signal = len(top_non_empty) < len(bottom_non_empty) or top_unique_count < len(top_non_empty)
        if not has_grouping_signal or self._second_line_is_data(frame, row_index, top, bottom):
            return None

        filled_top = forward_fill_labels(top)
        combined = []
        for upper, lower in zip(filled_top, bottom):
            if lower and upper and normalize_header(upper) != normalize_header(lower):
                combined.append(f"{upper}_{lower}")
            elif lower:
                combined.append(lower)
            elif upper:
                combined.append(upper)
            else:
                combined.append("")
        combined = trim_trailing_blanks(combined)
        combined_non_empty = [value for value in combined if value]
        if len(combined_non_empty) < 2:
            return None

        keyword_ratio = self._keyword_ratio(combined_non_empty)
        next_data_score = self._next_rows_data_score(frame, row_index + 2, len(combined))
        group_header_bonus = min(len(top_non_empty) / max(len(bottom_non_empty), 1), 0.5)
        score = 0.30 * keyword_ratio + 0.38 * next_data_score + 0.32 + 0.10 * group_header_bonus
        score = min(score, 1.0)
        duplicate_penalty = self._duplicate_penalty(combined_non_empty)
        headers = unique_headers(combined)
        warnings = ("2줄 헤더를 결합했습니다.",)
        if duplicate_penalty:
            warnings = warnings + ("중복 컬럼명이 있어 자동 구분명을 부여했습니다.",)
        return _Candidate(row_index, 2, tuple(headers), score - duplicate_penalty, warnings)

    def _score_merged_lines(
        self, frame: pd.DataFrame, texts: list[list[str]], row_index: int, line_count: int
    ) -> _Candidate | None:
        """사번, 성명은 세로로 합치고 '지급' 아래에 기본급, 수당을 적은 두세 줄짜리 제목. 급여 조회 화면을 내려받은 파일이 이렇다."""
        lines = texts[row_index : row_index + line_count]
        # 'A', 'D'처럼 한 글자짜리 영문은 프로그램이 붙인 열 기호라 이름으로 쓰지 않는다.
        lines[1:] = [["" if re.fullmatch(r"[A-Za-z]", value) else value for value in line] for line in lines[1:]]
        top, last = lines[0], lines[-1]
        first = next((index for index, value in enumerate(top) if value), None)
        if first is None or any(line[first] or not any(line) for line in lines[1:]) or sum(map(bool, last)) < 2:
            return None
        below = texts[row_index + line_count : row_index + line_count + 20]
        # 아랫줄에 첫 열이 비어 있고 그 아래 자료에는 첫 열이 차 있어야 세로로 합친 제목이다.
        if not below or sum(bool(row[first]) for row in below[:4]) * 2 <= len(below[:4]):
            return None
        if any(_DATA_VALUE_RE.fullmatch(value) for line in lines for value in line):
            return None
        if any(value and any(row[index] == value for row in below) for index, value in enumerate(last)):
            return None
        filled_lines = [forward_fill_labels(line) for line in lines[:-1]]
        covered = [index for index, value in enumerate(last) if value]
        # 묶음 이름이 옆 칸까지 이어지는 열이 절반은 되어야 묶음 제목으로 본다.
        spread = [index for index in covered if any(index and line[index] and line[index] == line[index - 1] for line in filled_lines)]
        if any(not filled_lines[-1][index] for index in covered) or len(spread) * 2 < len(covered):
            return None
        headers = self._merged_names(top, filled_lines, last) if line_count > 2 else [
            f"{group}_{value}" if value and group and normalize_header(group) != normalize_header(value) else value or upper
            for value, group, upper in zip(last, filled_lines[-1], top)
        ]
        keyword_ratio = self._keyword_ratio([value for value in headers if value])
        next_data_score = self._next_rows_data_score(frame, row_index + line_count, len(headers))
        score = min(0.42 + 0.30 * keyword_ratio + 0.38 * next_data_score + 0.02 * line_count, 1.0)
        return _Candidate(row_index, line_count, tuple(unique_headers(headers)), score, (f"{line_count}줄 헤더를 결합했습니다.",))

    def _merged_names(self, top: Sequence[str], filled_lines: list[list[str]], last: Sequence[str]) -> list[str]:
        """세 줄짜리는 맨 아랫줄 이름을 쓰고, 그 이름이 겹치는 열만 '합산_지급총액'처럼 가까운 묶음 이름을 앞에 붙인다."""
        names = [value or upper for value, upper in zip(last, top)]
        for groups in reversed(filled_lines):
            repeated = {name for name, count in Counter(name for name in names if name).items() if count > 1}
            names = [
                f"{group}_{name}" if value and name in repeated and group else name
                for name, value, group in zip(names, last, groups)
            ]
        return trim_trailing_blanks(names)

    def _second_line_is_data(
        self,
        frame: pd.DataFrame,
        row_index: int,
        top: Sequence[str],
        bottom: Sequence[str],
    ) -> bool:
        """한 칸짜리 제목 아래에 값이 바로 차 있으면 둘째 줄은 제목이 아니라 첫 자료 행이다."""
        own: list[tuple[int, str]] = []
        for index, label in enumerate(top):
            if not label or not bottom[index]:
                continue
            right = top[index + 1] if index + 1 < len(top) else None
            covers_next = right is not None and (right == label or (not right and bool(bottom[index + 1])))
            if covers_next or (index > 0 and top[index - 1] == label):
                continue
            own.append((index, bottom[index]))
        if any(_VALUE_LIKE_RE.search(value) and not _PERIOD_LABEL_RE.search(value) for _index, value in own):
            return True
        # 둘째 줄 값이 아래 자료에 또 나오면 자료다. 쪽마다 되풀이되는 제목 줄은 빼고 본다.
        following = [
            values
            for _, row in frame.iloc[row_index + 2 : row_index + 22].iterrows()
            if (values := [display_value(item) for item in row.tolist()]) != list(bottom)
        ]
        if any(value and any(values[index] == value for values in following) for index, value in enumerate(bottom)):
            return True
        # 자료를 제목으로 읽으면 한 사람이 소리 없이 사라지므로, 제목으로 볼 근거가 없으면 자료로 본다.
        plain = sum(1 for _index, value in own if not self._keyword_ratio([value]))
        return plain * 2 > len(own)

    def _keyword_ratio(self, values: Sequence[str]) -> float:
        if not values:
            return 0.0
        hits = 0
        for value in values:
            normalized = normalize_header(value)
            if normalized in HEADER_KEYWORDS or any(keyword in normalized for keyword in HEADER_KEYWORDS):
                hits += 1
        return min(hits / max(len(values), 1) * 2.0, 1.0)

    def _next_rows_data_score(self, frame: pd.DataFrame, start: int, width: int) -> float:
        if start >= len(frame.index):
            return 0.0
        sample = frame.iloc[start : min(start + 5, len(frame.index)), :width]
        if sample.empty:
            return 0.0
        row_scores = []
        for _, row in sample.iterrows():
            non_empty = sum(0 if is_blank(value) else 1 for value in row.tolist())
            row_scores.append(non_empty / max(width, 1))
        return min(sum(row_scores) / max(len(row_scores), 1) * 1.5, 1.0)

    def _duplicate_penalty(self, values: Sequence[str]) -> float:
        normalized = [normalize_header(value) for value in values if value]
        counts = Counter(normalized)
        duplicates = sum(count - 1 for count in counts.values() if count > 1)
        return min(duplicates * 0.05, 0.20)


def forward_fill_labels(values: Sequence[str]) -> list[str]:
    labels: list[str] = []
    current = ""
    for value in values:
        if value:
            current = value
        labels.append(current)
    return labels


def trim_trailing_blanks(values: Sequence[str]) -> list[str]:
    result = list(values)
    while result and not result[-1]:
        result.pop()
    return result


def unique_headers(values: Sequence[str]) -> list[str]:
    bases = [
        value.strip() if value and value.strip() else f"Column {index + 1}" for index, value in enumerate(values)
    ]
    # 원본에 "금액__2" 같은 이름이 이미 있으면 그 번호는 건너뛴다.
    taken = set(bases)
    counts: Counter[str] = Counter()
    result = []
    for index, base in enumerate(bases):
        key = normalize_header(base) or f"column{index + 1}"
        counts[key] += 1
        name = base
        if counts[key] > 1:
            while (name := f"{base}__{counts[key]}") in taken:
                counts[key] += 1
        taken.add(name)
        result.append(name)
    return result
