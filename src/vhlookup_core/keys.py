from __future__ import annotations

from dataclasses import dataclass
from itertools import combinations
from typing import Any

import pandas as pd

from vhlookup_core.mapper import ColumnMapper
from vhlookup_core.models import KeyCandidate, KeySpec
from vhlookup_core.normalization import normalize_header, normalize_key_parts


_IDENTIFIER_KEY_HINTS = ("사번", "직원번호", "직원id", "employeeid", "empid", "기관코드", "orgcode")
_PERIOD_KEY_HINTS = ("지급월", "기준월", "귀속월", "월", "날짜", "일자", "date", "month")
KEY_SCORE_ROW_LIMIT = 1000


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
        reference_sample = spread_sample(reference, score_row_limit)
        target_sample = spread_sample(target, score_row_limit)
        mapping = self.mapper.map_columns(list(target.columns), list(reference.columns), threshold=0.80)
        pairs = [
            (reference_column, target_column)
            for reference_column, target_column in mapping.target_to_source.items()
        ]
        pairs = self._with_data_overlap_pairs(reference_sample, target_sample, pairs)
        candidates: list[KeyCandidate] = []

        single_candidates: list[tuple[tuple[str, str], KeyCandidate]] = []
        for pair in pairs:
            candidate = self._score(reference_sample, target_sample, (pair[0],), (pair[1],))
            candidates.append(candidate)
            single_candidates.append((pair, candidate))

        best_single = max((candidate for _pair, candidate in single_candidates), key=lambda item: item.score, default=None)
        if (
            best_single is not None
            and best_single.score >= 0.98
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
        return sorted(candidates, key=lambda item: item.score, reverse=True)[:limit]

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
