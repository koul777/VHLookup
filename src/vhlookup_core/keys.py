from __future__ import annotations

from dataclasses import dataclass
from itertools import combinations
from typing import Literal

import pandas as pd

from vhlookup_core.mapper import ColumnMapper
from vhlookup_core.models import KeyCandidate, KeySpec
from vhlookup_core.normalization import loose_numeric_key, normalize_header, normalize_key_parts, normalize_key_value


_IDENTIFIER_KEY_HINTS = ("사번", "직원번호", "직원id", "employeeid", "empid", "기관코드", "orgcode")
_PERIOD_KEY_HINTS = ("지급월", "기준월", "귀속월", "월", "날짜", "일자", "date", "month")
KEY_SCORE_ROW_LIMIT = 1000


@dataclass(frozen=True)
class KeyProfile:
    exact_values: set[str]
    loose_values: set[str]
    completeness: float
    duplicate_ratio: float

    @classmethod
    def from_column(cls, series: pd.Series) -> KeyProfile:
        exact = series.map(normalize_key_value)
        return cls.from_keys(exact, exact.map(loose_numeric_key))

    @classmethod
    def from_keys(cls, exact: pd.Series, loose: pd.Series) -> KeyProfile:
        non_blank = exact[exact != ""]
        return cls(
            exact_values=set(non_blank),
            loose_values=set(loose[loose != ""]),
            completeness=len(non_blank) / max(len(exact), 1),
            duplicate_ratio=duplicate_ratio(non_blank),
        )

    def overlap(self, other: KeyProfile) -> tuple[float, float]:
        exact = len(self.exact_values & other.exact_values) / max(min(len(self.exact_values), len(other.exact_values)), 1)
        loose = len(self.loose_values & other.loose_values) / max(min(len(self.loose_values), len(other.loose_values)), 1)
        return max(exact, loose * 0.92), loose

    def column_score(self, other: KeyProfile) -> float:
        if not self.exact_values or not other.exact_values:
            return 0.0
        overlap, _ = self.overlap(other)
        completeness = min(self.completeness, other.completeness)
        uniqueness = 1 - max(self.duplicate_ratio, other.duplicate_ratio)
        return 0.55 * overlap + 0.20 * completeness + 0.25 * uniqueness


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
        pairs = list(mapping.target_to_source.items())
        reference_profiles: dict[str, KeyProfile] = {}
        target_profiles: dict[str, KeyProfile] = {}
        candidates: list[KeyCandidate] = []

        # Named pairs precede data-only matches and ties keep the first pair.
        # A perfect first score therefore cannot be displaced by another key.
        if pairs:
            ref, tgt = pairs[0]
            reference_profiles[ref] = KeyProfile.from_column(reference_sample[ref])
            target_profiles[tgt] = KeyProfile.from_column(target_sample[tgt])
            first = self._score(reference_profiles[ref], target_profiles[tgt], (ref,), (tgt,))
            if first.score == 1.0 and self._is_confident_single(first):
                return [first]
            candidates.append(first)

        for column in reference_sample:
            if column not in reference_profiles:
                reference_profiles[column] = KeyProfile.from_column(reference_sample[column])
        for column in target_sample:
            if column not in target_profiles:
                target_profiles[column] = KeyProfile.from_column(target_sample[column])
        pairs = self._with_data_overlap_pairs(reference_profiles, target_profiles, pairs)
        for ref, tgt in pairs[len(candidates):]:
            candidates.append(self._score(reference_profiles[ref], target_profiles[tgt], (ref,), (tgt,)))

        best_single = max(candidates, key=lambda item: item.score, default=None)
        if best_single is not None and self._is_confident_single(best_single):
            return [best_single]

        composite_pairs = [
            (candidate.reference_columns[0], candidate.target_columns[0])
            for candidate in sorted(candidates, key=lambda item: item.score, reverse=True)
            if candidate.score >= 0.45
        ][:12]
        for size in range(2, min(max_composite_size, len(composite_pairs)) + 1):
            for combo in combinations(composite_pairs, size):
                reference_cols = tuple(item[0] for item in combo)
                target_cols = tuple(item[1] for item in combo)
                reference_profile = KeyProfile.from_keys(*build_key_variants(reference_sample, reference_cols))
                target_profile = KeyProfile.from_keys(*build_key_variants(target_sample, target_cols))
                candidates.append(self._score(reference_profile, target_profile, reference_cols, target_cols))
        return sorted(candidates, key=lambda item: item.score, reverse=True)[:limit]

    @staticmethod
    def _is_confident_single(candidate: KeyCandidate) -> bool:
        return (
            candidate.score >= 0.98
            and candidate.duplicate_ratio_reference <= 0.001
            and candidate.duplicate_ratio_target <= 0.001
        )

    def _with_data_overlap_pairs(
        self,
        reference_profiles: dict[str, KeyProfile],
        target_profiles: dict[str, KeyProfile],
        name_pairs: list[tuple[str, str]],
    ) -> list[tuple[str, str]]:
        seen = set(name_pairs)
        used_reference_columns = {reference_column for reference_column, _target_column in name_pairs}
        used_target_columns = {target_column for _reference_column, target_column in name_pairs}
        data_pairs: list[tuple[float, tuple[str, str]]] = []
        for reference_column in reference_profiles:
            if reference_column in used_reference_columns:
                continue
            for target_column in target_profiles:
                if target_column in used_target_columns:
                    continue
                pair = (reference_column, target_column)
                if pair in seen:
                    continue
                score = reference_profiles[reference_column].column_score(target_profiles[target_column])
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

    def _score(
        self,
        reference: KeyProfile,
        target: KeyProfile,
        reference_cols: tuple[str, ...],
        target_cols: tuple[str, ...],
    ) -> KeyCandidate:
        effective_overlap_ratio, loose_overlap_ratio = reference.overlap(target)
        completeness = min(reference.completeness, target.completeness)
        uniqueness = 1 - max(reference.duplicate_ratio, target.duplicate_ratio)
        business_key_bonus = 0.03 if self._looks_like_period_composite_key(reference_cols, target_cols) else 0.0
        score = 0.50 * effective_overlap_ratio + 0.25 * completeness + 0.25 * uniqueness + business_key_bonus
        return KeyCandidate(
            reference_columns=reference_cols,
            target_columns=target_cols,
            score=round(max(0.0, min(score, 1.0)), 4),
            duplicate_ratio_reference=round(reference.duplicate_ratio, 4),
            duplicate_ratio_target=round(target.duplicate_ratio, 4),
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
        return frame[columns[0]].map(lambda value: normalize_key_value(value, normalization))
    values = (
        normalize_key_parts(row, normalization)
        for row in frame.loc[:, list(columns)].itertuples(index=False, name=None)
    )
    return pd.Series(values, index=frame.index, dtype=object)


def build_key_variants(frame: pd.DataFrame, columns: tuple[str, ...]) -> tuple[pd.Series, pd.Series]:
    exact = build_key_series(frame, columns)
    if len(columns) == 1:
        return exact, exact.map(loose_numeric_key)
    return exact, build_key_series(frame, columns, "loose_numeric")


def infer_key_series(
    reference: pd.DataFrame,
    target: pd.DataFrame,
    reference_columns: tuple[str, ...],
    target_columns: tuple[str, ...],
) -> tuple[Literal["text", "loose_numeric"], pd.Series, pd.Series]:
    reference_text, reference_loose = build_key_variants(reference, reference_columns)
    target_text, target_loose = build_key_variants(target, target_columns)
    exact_overlap = len((set(reference_text) & set(target_text)) - {""})
    loose_overlap = len((set(reference_loose) & set(target_loose)) - {""})
    if loose_overlap > exact_overlap:
        return "loose_numeric", reference_loose, target_loose
    return "text", reference_text, target_text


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
