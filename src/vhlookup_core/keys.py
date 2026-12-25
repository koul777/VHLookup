from __future__ import annotations

import re
from dataclasses import dataclass
from itertools import combinations
from numbers import Number
from typing import Any

import pandas as pd

from vhlookup_core.mapper import ColumnMapper
from vhlookup_core.models import KeyCandidate, KeySpec
from vhlookup_core.normalization import is_blank, is_total_label, normalize_header, normalize_key_parts, normalize_key_value


_IDENTIFIER_KEY_HINTS = ("사번", "직원번호", "직원id", "employeeid", "empid", "기관코드", "orgcode")
_PERIOD_KEY_HINTS = ("지급월", "기준월", "귀속월", "월", "날짜", "일자", "date", "month")
KEY_SCORE_ROW_LIMIT = 1000
# 사람마다 하나씩 주는 번호와, 그 밖에 번호를 담는 열의 이름. 두 파일에 있으면 성명보다 먼저 기준열로 쓴다.
_PERSON_NUMBER_RE = re.compile(r"사번|직원번호|사원번호|교번|학번|직번|개인번호|직원id|employeeid|empid")
_NUMBER_TITLE_RE = re.compile(r"orgcode|(?:번호|코드)$|^id$")
_PERSON_NAME_RE = re.compile(
    r"(?:한글|국문|직원|교직원|임직원|사원|근로자|대상자|신청자)?(?:성명|이름)(?:한글|국문)?|(?:직원|교직원|임직원|사원|대상자|신청자)명"
    r"|(?:full|employee|emp)?name"
)
# 이름이 같은 두 행이 같은 사람인지 가려 주는 열.
_SAME_PERSON_RE = re.compile(_PERSON_NUMBER_RE.pattern + r"|생년월일|주민등록번호|이메일|휴대폰|휴대전화|핸드폰|email")
_LEADING_ZERO_RE = re.compile(r"(^|\x1f)0+(?=\d+(?:\x1f|$))")
# 행에 매긴 번호의 이름. 제목이 빈 열은 "Column 1"처럼 읽는다.
_ROW_NUMBER_TITLE_RE = re.compile(r"#|연번|순번|번호|일련번호|행번호|순서|순|순위|구분|no|num|seq|index|column\d+")


def row_numbers(title: object, values: pd.Series) -> list[int]:
    """'연번', '순위'처럼 행에 매긴 번호 열이면 위에서부터 그 번호들, 아니면 빈 목록. 빈칸과 합계 줄은 뺀다."""
    if not _ROW_NUMBER_TITLE_RE.fullmatch(normalize_header(title)):
        return []
    texts = [normalize_key_value(value, "loose_numeric") for value in values if not is_blank(value) and not is_total_label(value)]
    return [int(text) for text in texts] if all(text.isdecimal() for text in texts) else []


def counts_rows(title: object, values: pd.Series) -> bool:
    """파일마다 위에서부터 새로 매기는 번호 열인지. 번호가 건너뛰거나 섞여 있으면 행을 따라다니는 번호로 본다."""
    if normalize_header(title) == "원본행번호":
        return True
    numbers = row_numbers(title, values)
    return bool(numbers) and all(later in (number + 1, 1) for number, later in zip(numbers, numbers[1:]))


def shared_row_count_column(reference: pd.DataFrame, target: pd.DataFrame) -> str | None:
    """두 표에 모두 새로 매긴 번호 열이 있으면 첫 표에서 쓰는 이름."""
    if not any(counts_rows(column, target[column]) for column in target.columns):
        return None
    return next((str(column) for column in reference.columns if counts_rows(column, reference[column])), None)


@dataclass(frozen=True)
class _ColumnProfile:
    exact_values: set[str]
    loose_values: set[str]
    exact_unique_count: int
    loose_unique_count: int
    completeness: float
    uniqueness: float


class KeyRecommender:
    def __init__(self, mapper: ColumnMapper | None = None) -> None:
        self.mapper = mapper or ColumnMapper()

    def recommend(
        self,
        reference: pd.DataFrame,
        target: pd.DataFrame,
        max_composite_size: int = 2,
        limit: int = 5,
        score_row_limit: int = KEY_SCORE_ROW_LIMIT,
    ) -> list[KeyCandidate]:
        mapping = self.mapper.map_columns(list(target.columns), list(reference.columns), threshold=0.80)
        # '연번'은 파일마다 1부터 매겨 값이 늘 겹친다. 양쪽 다 그런 열로 맞추면 다른 사람의 값이 붙는다.
        reference_counts = {column for column in reference.columns if counts_rows(column, reference[column])}
        target_counts = {column for column in target.columns if counts_rows(column, target[column])}
        reference_sample, target_sample = self._samples_of_same_rows(
            reference, target, score_row_limit, reference_counts, target_counts
        )
        pairs = [
            (reference_column, target_column)
            for reference_column, target_column in mapping.target_to_source.items()
            if reference_column not in reference_counts or target_column not in target_counts
        ]
        pairs = self._with_data_overlap_pairs(
            reference_sample.drop(columns=list(reference_counts)),
            target_sample.drop(columns=list(target_counts)),
            pairs,
        )
        numbered = {
            pair for pair in pairs if row_numbers(pair[0], reference[pair[0]]) or row_numbers(pair[1], target[pair[1]])
        }
        candidates: list[KeyCandidate] = []
        named = {pair for pair in pairs if any(_PERSON_NAME_RE.fullmatch(normalize_header(title)) for title in pair)}

        single_candidates: list[tuple[tuple[str, str], KeyCandidate]] = []
        for pair in pairs:
            candidate = self._score(reference_sample, target_sample, (pair[0],), (pair[1],))
            candidates.append(candidate)
            single_candidates.append((pair, candidate))

        person_numbers = self._person_numbers(reference_sample, target_sample, single_candidates, named, numbered)
        if not person_numbers:
            named = set()
        best_pair, best_single = max(
            (item for item in single_candidates if item[0] not in numbered | named),
            key=lambda item: item[1].score,
            default=(None, None),
        )
        if (
            best_single is not None
            # 앞자리 0이 한쪽에서만 빠진 사번은 0.98에 못 미친다. 0을 빼고 거의 다 겹치면 똑같이 확실하다.
            and (best_single.score >= 0.98 or (best_pair in person_numbers and best_single.loose_overlap_score >= 0.96))
            and best_single.duplicate_ratio_reference <= 0.001
            and best_single.duplicate_ratio_target <= 0.001
        ):
            return [best_single]

        composite_pairs = [
            pair
            for pair, candidate in sorted(single_candidates, key=lambda item: item[1].score, reverse=True)
            if candidate.score >= 0.45
        ][:12]
        for size in range(2, min(max_composite_size, len(composite_pairs)) + 1):
            for combo in combinations(composite_pairs, size):
                reference_cols = tuple(item[0] for item in combo)
                target_cols = tuple(item[1] for item in combo)
                candidates.append(self._score(reference_sample, target_sample, reference_cols, target_cols))
        candidates.sort(key=lambda item: item.score, reverse=True)
        first, names_only = [], []
        for candidate in candidates:
            used = set(zip(candidate.reference_columns, candidate.target_columns))
            (names_only if used & named and not used & person_numbers else first).append(candidate)
        return self._numbered_last(first + names_only, numbered)[:limit]

    def _person_numbers(
        self,
        reference: pd.DataFrame,
        target: pd.DataFrame,
        candidates: list[tuple[tuple[str, str], KeyCandidate]],
        named: set[tuple[str, str]],
        numbered: set[tuple[str, str]],
    ) -> set[tuple[str, str]]:
        """성명보다 먼저 기준열로 쓸 사번 같은 번호 열. 성명으로 맞추면 이름이 같은 다른 사람의 값이 붙는다.

        빈칸이 많거나, 앞자리 0을 빼고도 절반이 안 겹치거나(번호 체계가 다름), 성명보다 많이 되풀이되는 코드(부서코드)는 뺀다.
        """
        names = [candidate for pair, candidate in candidates if pair in named]
        if not names:
            return set()
        most_repeated = [max(getattr(name, side) for name in names) for side in ("duplicate_ratio_reference", "duplicate_ratio_target")]
        found = set()
        for pair, candidate in candidates:
            titles = [normalize_header(title) for title in pair]
            rarely_repeated = (
                candidate.duplicate_ratio_reference <= most_repeated[0] and candidate.duplicate_ratio_target <= most_repeated[1]
            )
            if pair in numbered | named or candidate.loose_overlap_score < 0.5:
                continue
            if any(map(_PERSON_NUMBER_RE.search, titles)) or (rarely_repeated and any(map(_NUMBER_TITLE_RE.search, titles))):
                if all(values.map(is_blank).mean() <= 0.1 for values in (reference[pair[0]], target[pair[1]])):
                    found.add(pair)
        return found

    def _samples_of_same_rows(
        self, reference: pd.DataFrame, target: pd.DataFrame, limit: int, reference_counts: set[Any], target_counts: set[Any]
    ) -> tuple[pd.DataFrame, pd.DataFrame]:
        """기준열 점수를 잴 표본. 큰 쪽 표본은 작은 쪽 표본에 있는 사람의 행으로 고른다.

        두 파일에서 같은 간격으로만 뽑으면 줄 순서나 행 수가 다를 때 서로 다른 사람이 뽑혀 사번이 하나도 겹치지 않는다.
        그러면 '부서'처럼 되풀이되는 열이 기준열이 되어 행이 몇 배로 불어난다.
        """
        samples = spread_sample(reference, limit), spread_sample(target, limit)
        if max(len(reference), len(target)) <= limit:
            return samples
        left, right = (
            self._distinct_columns(frame, sample, counts)
            for frame, sample, counts in ((reference, samples[0], reference_counts), (target, samples[1], target_counts))
        )
        shares = [
            (len(ours & theirs) / min(len(ours), len(theirs)), left_keys, right_keys)
            for left_keys, ours in left
            for right_keys, theirs in right
        ]
        share, left_keys, right_keys = max(shares, key=lambda item: item[0], default=(0.0, None, None))
        if share < 0.1:
            return samples
        small_first = len(reference) <= len(target)
        small, small_keys, large, large_keys = (
            (reference, left_keys, target, right_keys) if small_first else (target, right_keys, reference, left_keys)
        )
        small_sample = spread_sample(small, limit)
        same = large_keys.isin(set(small_keys.loc[small_sample.index]) - {""})
        others = large[~large_keys.isin(set(small_keys))]
        room = max(0, limit - int(same.sum()))
        large_sample = pd.concat([spread_sample(large[same], limit * 3), spread_sample(others, room) if room else others.iloc[:0]])
        return (small_sample, large_sample) if small_first else (large_sample, small_sample)

    def _distinct_columns(self, frame: pd.DataFrame, sample: pd.DataFrame, counts: set[Any]) -> list[tuple[pd.Series, set[str]]]:
        """행을 거의 하나씩 가려내는 열의 기준값(파일 전체)과 그 종류."""
        found = []
        for column in frame.columns:
            keys = build_key_series(sample, (column,), "loose_numeric") if column not in counts else pd.Series(dtype=object)
            filled = keys[keys != ""]
            if len(filled) >= 0.9 * len(sample) and filled.nunique() >= 0.5 * len(filled):
                whole = build_key_series(frame, (column,), "loose_numeric")
                found.append((whole, set(whole) - {""}))
            if len(found) == 8:
                break
        return found

    def _numbered_last(self, candidates: list[KeyCandidate], numbered: set[tuple[str, str]]) -> list[KeyCandidate]:
        """'순위'는 두 파일에서 뜻이 달라도 값이 겹친다. 행을 가려낼 다른 열이 있으면 그 뒤로 미룬다."""
        first = [
            candidate
            for candidate in candidates
            if numbered.isdisjoint(zip(candidate.reference_columns, candidate.target_columns))
        ]
        if not first or first[0].score < 0.6 or max(first[0].duplicate_ratio_reference, first[0].duplicate_ratio_target) > 0.1:
            return candidates
        return first + [candidate for candidate in candidates if candidate not in first]

    def _with_data_overlap_pairs(
        self,
        reference: pd.DataFrame,
        target: pd.DataFrame,
        name_pairs: list[tuple[str, str]],
    ) -> list[tuple[str, str]]:
        seen = set(name_pairs)
        used_reference_columns = {reference_column for reference_column, _target_column in name_pairs}
        used_target_columns = {target_column for _reference_column, target_column in name_pairs}
        reference_profiles = self._column_profiles(reference)
        target_profiles = self._column_profiles(target)
        data_pairs: list[tuple[float, tuple[str, str]]] = []
        for reference_column in reference.columns:
            if reference_column in used_reference_columns:
                continue
            for target_column in target.columns:
                if target_column in used_target_columns:
                    continue
                pair = (reference_column, target_column)
                if pair in seen:
                    continue
                score = self._single_column_data_score(
                    reference_profiles[reference_column],
                    target_profiles[target_column],
                )
                if score >= 0.75:
                    data_pairs.append((score, pair))

        ordered_pairs = list(name_pairs)
        for _score, pair in sorted(data_pairs, key=lambda item: item[0], reverse=True):
            reference_column, target_column = pair
            if pair in seen or reference_column in used_reference_columns or target_column in used_target_columns:
                continue
            ordered_pairs.append(pair)
            seen.add(pair)
            used_reference_columns.add(reference_column)
            used_target_columns.add(target_column)
            if len(ordered_pairs) >= 12:
                break
        return ordered_pairs

    def _column_profiles(self, frame: pd.DataFrame) -> dict[Any, _ColumnProfile]:
        return {column: self._column_profile(frame[column]) for column in frame.columns}

    def _column_profile(self, series: pd.Series) -> _ColumnProfile:
        exact = series.map(lambda value: normalize_key_parts([value]))
        loose = series.map(lambda value: normalize_key_parts([value], "loose_numeric"))
        exact_non_blank = exact[exact != ""]
        loose_non_blank = loose[loose != ""]
        completeness = len(exact_non_blank) / max(len(series), 1)
        uniqueness = 1 - duplicate_ratio(exact_non_blank)
        return _ColumnProfile(
            exact_values=set(exact_non_blank),
            loose_values=set(loose_non_blank),
            exact_unique_count=int(exact_non_blank.nunique()),
            loose_unique_count=int(loose_non_blank.nunique()),
            completeness=completeness,
            uniqueness=uniqueness,
        )

    def _single_column_data_score(self, reference: _ColumnProfile, target: _ColumnProfile) -> float:
        if not reference.exact_values or not target.exact_values:
            return 0.0

        exact_overlap = len(reference.exact_values.intersection(target.exact_values))
        exact_denominator = max(min(reference.exact_unique_count, target.exact_unique_count), 1)
        loose_overlap = len(reference.loose_values.intersection(target.loose_values))
        loose_denominator = max(min(reference.loose_unique_count, target.loose_unique_count), 1)
        overlap_ratio = max(exact_overlap / exact_denominator, (loose_overlap / loose_denominator) * 0.92)
        completeness = min(reference.completeness, target.completeness)
        uniqueness = min(reference.uniqueness, target.uniqueness)
        return 0.55 * overlap_ratio + 0.20 * completeness + 0.25 * uniqueness

    def _score(
        self,
        reference: pd.DataFrame,
        target: pd.DataFrame,
        reference_cols: tuple[str, ...],
        target_cols: tuple[str, ...],
    ) -> KeyCandidate:
        reference_keys = build_key_series(reference, reference_cols)
        target_keys = build_key_series(target, target_cols)
        loose_reference_keys = build_key_series(reference, reference_cols, normalization="loose_numeric")
        loose_target_keys = build_key_series(target, target_cols, normalization="loose_numeric")
        reference_non_blank = reference_keys[reference_keys != ""]
        target_non_blank = target_keys[target_keys != ""]
        loose_reference_non_blank = loose_reference_keys[loose_reference_keys != ""]
        loose_target_non_blank = loose_target_keys[loose_target_keys != ""]
        duplicate_reference = duplicate_ratio(reference_non_blank)
        duplicate_target = duplicate_ratio(target_non_blank)
        overlap = len(set(reference_non_blank).intersection(set(target_non_blank)))
        denominator = max(min(reference_non_blank.nunique(), target_non_blank.nunique()), 1)
        overlap_ratio = overlap / denominator
        loose_overlap = len(set(loose_reference_non_blank).intersection(set(loose_target_non_blank)))
        loose_denominator = max(min(loose_reference_non_blank.nunique(), loose_target_non_blank.nunique()), 1)
        loose_overlap_ratio = loose_overlap / loose_denominator
        effective_overlap_ratio = max(overlap_ratio, loose_overlap_ratio * 0.92)
        completeness = min(
            len(reference_non_blank) / max(len(reference), 1),
            len(target_non_blank) / max(len(target), 1),
        )
        uniqueness = 1 - max(duplicate_reference, duplicate_target)
        business_key_bonus = 0.03 if self._looks_like_period_composite_key(reference_cols, target_cols) else 0.0
        score = 0.50 * effective_overlap_ratio + 0.25 * completeness + 0.25 * uniqueness + business_key_bonus
        return KeyCandidate(
            reference_columns=reference_cols,
            target_columns=target_cols,
            score=round(max(0.0, min(score, 1.0)), 4),
            duplicate_ratio_reference=round(duplicate_reference, 4),
            duplicate_ratio_target=round(duplicate_target, 4),
            loose_overlap_score=round(loose_overlap_ratio, 4),
        )

    def _looks_like_period_composite_key(
        self,
        reference_cols: tuple[str, ...],
        target_cols: tuple[str, ...],
    ) -> bool:
        if len(reference_cols) < 2:
            return False
        normalized = [normalize_header(column) for column in (*reference_cols, *target_cols)]
        has_identifier = any(any(hint in column for hint in _IDENTIFIER_KEY_HINTS) for column in normalized)
        has_period = any(any(hint in column for hint in _PERIOD_KEY_HINTS) for column in normalized)
        return has_identifier and has_period


def build_key_series(
    frame: pd.DataFrame,
    columns: tuple[str, ...],
    normalization: str = "text",
) -> pd.Series:
    if not columns:
        raise ValueError("At least one key column is required.")
    missing = [column for column in columns if column not in frame.columns]
    if missing:
        raise KeyError(f"Missing key columns: {missing}")
    if len(columns) == 1:
        return frame[columns[0]].map(lambda value: normalize_key_parts((value,), normalization))
    values = (
        normalize_key_parts(row, normalization)
        for row in frame.loc[:, list(columns)].itertuples(index=False, name=None)
    )
    return pd.Series(values, index=frame.index, dtype=object)


def zero_variants(loose: pd.Series, exact: pd.Series) -> set[str]:
    """'0012'와 '12'처럼 앞자리 0만 다른 값이 한 표에 둘 이상 있는 기준값(0을 뺀 모양)."""
    pairs = pd.DataFrame({"loose": loose, "exact": exact}).drop_duplicates()
    return set(pairs["loose"][pairs["loose"].duplicated()]) - {""}


PairedKeys = tuple[pd.Series, pd.Series, dict[str, str]]


def pair_keys(reference: pd.DataFrame, target: pd.DataFrame, key_spec: KeySpec) -> PairedKeys:
    """두 표의 기준값과, 양쪽에 다 있어도 누구인지 정할 수 없어 잇지 않을 기준값(값: 확인사항 종류)."""
    frames = ((reference, key_spec.reference_key_columns), (target, key_spec.target_columns()))
    keys = [build_key_series(frame, columns, key_spec.normalization) for frame, columns in frames]
    undecided: dict[str, str] = {}
    is_loose = key_spec.normalization == "loose_numeric"
    exact = [build_key_series(frame, columns) for frame, columns in frames] if is_loose else keys
    if any(_LEADING_ZERO_RE.search(key) for texts in exact for key in texts):
        loose = keys if is_loose else [side.map(lambda key: _LEADING_ZERO_RE.sub(r"\1", key)) for side in keys]
        unclear = set().union(*map(zero_variants, loose, exact)) & set(loose[0]) & set(loose[1])
        for key in unclear:
            rows = [side == key for side in loose]
            written = [set(texts[mask]) for texts, mask in zip(exact, rows)]
            if written[0] == written[1]:
                if is_loose:  # 두 파일에 같은 값이 다 있으면 적힌 그대로 잇는다.
                    keys = [side.mask(mask, texts) for side, texts, mask in zip(keys, exact, rows)]
            elif is_loose:
                undecided[key] = "leading_zero_unclear"
            elif any(
                isinstance(value, Number)
                for (frame, columns), mask in zip(frames, rows)
                for row in frame.loc[mask, list(columns)].itertuples(index=False, name=None)
                for value in row
            ):  # 숫자 칸의 12는 0012였을 수 있다. 양쪽 다 글자면 적힌 그대로가 맞다.
                undecided.update(dict.fromkeys(written[0] & written[1], "leading_zero_unclear"))
    titles = [[normalize_header(column) for column in columns] for _frame, columns in frames]
    if any(_PERSON_NAME_RE.fullmatch(title) for side in titles for title in side) and not any(map(_SAME_PERSON_RE.search, titles[1])):
        once = set(keys[0][~keys[0].duplicated(keep=False)]) - {""}
        repeated = keys[1][keys[1].duplicated(keep=False) & keys[1].isin(once)]
        proofs = [column for column in target.columns if _SAME_PERSON_RE.search(normalize_header(column))]
        for key, places in repeated.groupby(repeated, sort=False).groups.items():
            found = [{normalize_key_value(value, "loose_numeric") for value in target.loc[places, column]} for column in proofs]
            filled = [values for values in found if values != {""}]
            if not filled or any(len(values) > 1 for values in filled):
                undecided.setdefault(key, "same_name_unclear")
    return keys[0], keys[1], undecided


_KEY_GAP_RE = re.compile(r"[\s\-\u2010-\u2015\u2212\u200b\ufeff]+")


def separator_twins(left: pd.Series, right: pd.Series) -> dict[int, int]:
    """공백, 하이픈, 대소문자만 달라 짝을 짓지 못한 기준값의 자리. 왼쪽 자리마다 오른쪽 자리를 준다.

    빼고 나면 같아지는 값이 한쪽에 둘 이상이거나 끊은 자리가 다르면('1-11'과 '11-1') 넣지 않는다.
    """

    def places(keys: pd.Series) -> dict[str, dict[str, int]]:
        found: dict[str, dict[str, int]] = {}
        for index, key in keys.items():
            if key:
                found.setdefault(_KEY_GAP_RE.sub("", key).casefold(), {}).setdefault(key, int(index))
        return found

    twins: dict[int, int] = {}
    right_places = places(right)
    for squashed, left_keys in places(left).items():
        right_keys = right_places.get(squashed, {})
        if len(left_keys) != 1 or len(right_keys) != 1:
            continue
        (left_key, left_index), (right_key, right_index) = *left_keys.items(), *right_keys.items()
        marked = [_KEY_GAP_RE.sub("-", key).casefold() for key in (left_key, right_key)]
        if left_key != right_key and (squashed in marked or marked[0] == marked[1]):
            twins[left_index] = right_index
    return twins


def duplicate_ratio(series: pd.Series) -> float:
    if series.empty:
        return 0.0
    duplicate_count = int(series.duplicated(keep=False).sum())
    return duplicate_count / len(series)


def spread_sample(frame: pd.DataFrame, limit: int) -> pd.DataFrame:
    """Take a repeatable sample across the file instead of only its first rows."""
    if limit <= 0:
        raise ValueError("표본 행 수는 1 이상이어야 합니다.")
    if len(frame) <= limit:
        return frame
    if limit == 1:
        return frame.iloc[:1]
    positions = [int(index * (len(frame) - 1) / (limit - 1)) for index in range(limit)]
    return frame.iloc[positions]


def review_key_pair(reference: pd.DataFrame, target: pd.DataFrame, key_spec: KeySpec) -> dict[str, int | float]:
    """Summarize the rows at risk before a lookup, using the actual key rules."""
    if len(key_spec.reference_key_columns) != len(key_spec.target_columns()):
        raise ValueError("양쪽 키 컬럼 수가 다릅니다.")
    reference_keys = build_key_series(reference, key_spec.reference_key_columns, key_spec.normalization)
    target_keys = build_key_series(target, key_spec.target_columns(), key_spec.normalization)
    reference_non_blank = reference_keys[reference_keys != ""]
    target_non_blank = target_keys[target_keys != ""]
    reference_unique = set(reference_non_blank)
    target_unique = set(target_non_blank)
    matched = reference_unique & target_unique
    return {
        "reference_rows": len(reference),
        "target_rows": len(target),
        "blank_reference_rows": int((reference_keys == "").sum()),
        "blank_target_rows": int((target_keys == "").sum()),
        "duplicate_reference_rows": int(reference_non_blank.duplicated(keep=False).sum()),
        "duplicate_target_rows": int(target_non_blank.duplicated(keep=False).sum()),
        "matched_key_count": len(matched),
        "unmatched_reference_keys": len(reference_unique - target_unique),
        "unmatched_target_keys": len(target_unique - reference_unique),
        "match_rate": round(len(matched) / max(len(target_unique), 1), 4),
    }
