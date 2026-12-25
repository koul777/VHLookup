from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Literal

import pandas as pd

from vhlookup_core.keys import KeyRecommender, build_key_series, shared_row_count_column
from vhlookup_core.mapper import ColumnMapper
from vhlookup_core.models import KeySpec
from vhlookup_core.normalization import normalize_header


@dataclass(frozen=True)
class AutoLookupPlan:
    key_spec: KeySpec
    value_columns: tuple[str, ...]
    confidence: float
    evidence_rows: tuple[dict[str, Any], ...] = ()
    warnings: tuple[str, ...] = ()


class AutoLookupPlanner:
    def __init__(
        self,
        key_recommender: KeyRecommender | None = None,
        mapper: ColumnMapper | None = None,
    ) -> None:
        self.mapper = mapper or ColumnMapper()
        self.key_recommender = key_recommender or KeyRecommender(self.mapper)

    def infer_lookup_plan(
        self,
        reference: pd.DataFrame,
        target: pd.DataFrame,
        preferred_reference_key_columns: tuple[str, ...] = (),
        preferred_target_key_columns: tuple[str, ...] = (),
        preferred_value_columns: tuple[str, ...] = (),
        needs_values: bool = True,
    ) -> AutoLookupPlan:
        warnings: list[str] = []
        evidence_rows: list[dict[str, Any]] = []
        key_spec: KeySpec
        confidence = 1.0

        if preferred_reference_key_columns:
            target_key_columns = self._resolve_target_key_columns(
                target,
                preferred_reference_key_columns,
                preferred_target_key_columns,
            )
            normalization = self.infer_key_normalization(
                reference,
                target,
                preferred_reference_key_columns,
                target_key_columns,
            )
            key_spec = KeySpec(
                reference_key_columns=preferred_reference_key_columns,
                target_key_columns=target_key_columns,
                normalization=normalization,
            )
            for reference_column, target_column in zip(preferred_reference_key_columns, target_key_columns):
                evidence_rows.append(
                    {
                        "역할": "키 컬럼",
                        "기준표 컬럼": reference_column,
                        "대상표 컬럼": target_column,
                        "신뢰도": 1.0,
                        "추천 방식": "템플릿/사용자 입력 기반 자동 매칭",
                        "검토 메모": "선택한 업무 템플릿 또는 입력값을 기준으로 대상표 컬럼명을 맞췄습니다.",
                    }
                )
        else:
            candidates = self.key_recommender.recommend(reference, target, limit=1)
            count_column = shared_row_count_column(reference, target)
            if not candidates and count_column:
                raise ValueError(
                    f"양쪽에 함께 있는 열이 '{count_column}'처럼 파일마다 새로 매기는 번호뿐이라 같은 사람인지 알 수 없습니다. "
                    "이 번호로 맞춰도 되는 자료면 기준열로 직접 고르세요."
                )
            if not candidates:
                raise ValueError("자동으로 키 컬럼 후보를 찾지 못했습니다.")
            best = candidates[0]
            if count_column and max(best.duplicate_ratio_reference, best.duplicate_ratio_target) > 0:
                warnings.append(
                    f"'{count_column}'은 파일마다 새로 매기는 번호로 보여 기준열에서 뺐습니다. "
                    "고른 기준열에는 같은 값이 여러 번 나오니 맞는지 확인하세요."
                )
            confidence = best.score
            normalization = self.infer_key_normalization(
                reference,
                target,
                best.reference_columns,
                best.target_columns,
            )
            key_spec = KeySpec(
                reference_key_columns=best.reference_columns,
                target_key_columns=best.target_columns,
                normalization=normalization,
            )
            for reference_column, target_column in zip(best.reference_columns, best.target_columns):
                evidence_rows.append(
                    {
                        "역할": "키 컬럼",
                        "기준표 컬럼": reference_column,
                        "대상표 컬럼": target_column,
                        "신뢰도": best.score,
                        "추천 방식": "컬럼명 유사도 + 데이터 겹침",
                        "검토 메모": f"느슨한 형식 비교 겹침 점수: {best.loose_overlap_score}",
                    }
                )
            if best.score < 0.55:
                warnings.append("키 컬럼 자동 추천 신뢰도가 낮습니다. 실행 전 미리보기 확인이 필요합니다.")
            if normalization == "loose_numeric":
                warnings.append("앞자리 0 등 표시 형식이 다른 키 값이 있을 수 있습니다.")

        value_columns = (
            self._resolve_value_columns(reference, target, key_spec.reference_key_columns, preferred_value_columns)
            if needs_values
            else ()
        )
        missing_values = [column for column in preferred_value_columns if column not in reference.columns]
        if needs_values and missing_values:
            warnings.append(f"가져오려던 열이 기준표에 없습니다: {', '.join(missing_values)}. 가져온 열: {', '.join(map(str, value_columns))}")
        if needs_values and not value_columns:
            raise ValueError("붙일 열이 없습니다. 기준열 말고 가져올 열이 있는 파일인지 확인하세요.")
        for value_column in value_columns:
            evidence_rows.append(
                {
                    "역할": "가져올 컬럼",
                    "기준표 컬럼": value_column,
                    "대상표 컬럼": "",
                    "신뢰도": confidence,
                    "추천 방식": "붙일 자료에만 있는 열을 자동으로 골랐습니다.",
                    "검토 메모": "기준값 열과 이미 있는 열은 뺐습니다.",
                }
            )

        return AutoLookupPlan(
            key_spec=key_spec,
            value_columns=value_columns,
            confidence=round(confidence, 4),
            evidence_rows=tuple(evidence_rows),
            warnings=tuple(warnings),
        )

    def infer_key_normalization(
        self,
        reference: pd.DataFrame,
        target: pd.DataFrame,
        reference_key_columns: tuple[str, ...],
        target_key_columns: tuple[str, ...],
    ) -> Literal["text", "loose_numeric"]:
        reference_text = build_key_series(reference, reference_key_columns)
        target_text = build_key_series(target, target_key_columns)
        reference_loose = build_key_series(reference, reference_key_columns, normalization="loose_numeric")
        target_loose = build_key_series(target, target_key_columns, normalization="loose_numeric")

        exact_overlap = len(set(reference_text[reference_text != ""]).intersection(set(target_text[target_text != ""])))
        shared = set(reference_loose[reference_loose != ""]).intersection(set(target_loose[target_loose != ""]))
        # 한 표에 '0012'와 '12'가 함께 있으면 0을 뺀 값으로는 하나로 세므로, 적힌 모양의 수로 견준다.
        loose_overlap = min(
            texts[loose.isin(shared)].nunique() for texts, loose in ((reference_text, reference_loose), (target_text, target_loose))
        )
        if loose_overlap > exact_overlap:
            return "loose_numeric"
        return "text"

    def infer_reconciliation_key_spec(
        self,
        reference: pd.DataFrame,
        target: pd.DataFrame,
        preferred_reference_key_columns: tuple[str, ...] = (),
        preferred_target_key_columns: tuple[str, ...] = (),
    ) -> AutoLookupPlan:
        plan = self.infer_lookup_plan(
            reference,
            target,
            preferred_reference_key_columns=preferred_reference_key_columns,
            preferred_target_key_columns=preferred_target_key_columns,
            needs_values=False,
        )
        key_evidence = tuple(row for row in plan.evidence_rows if row.get("역할") == "키 컬럼")
        return AutoLookupPlan(
            key_spec=plan.key_spec,
            value_columns=(),
            confidence=plan.confidence,
            evidence_rows=key_evidence,
            warnings=plan.warnings,
        )

    def _resolve_target_key_columns(
        self,
        target: pd.DataFrame,
        reference_key_columns: tuple[str, ...],
        preferred_target_key_columns: tuple[str, ...],
    ) -> tuple[str, ...]:
        if preferred_target_key_columns and all(column in target.columns for column in preferred_target_key_columns):
            return preferred_target_key_columns
        if all(column in target.columns for column in reference_key_columns):
            return reference_key_columns
        mapping = self.mapper.map_columns(list(target.columns), list(reference_key_columns), threshold=0.70)
        resolved = tuple(mapping.target_to_source.get(column, column) for column in reference_key_columns)
        missing = [column for column in resolved if column not in target.columns]
        if missing:
            raise KeyError(f"대상표에서 키 컬럼을 자동 매칭하지 못했습니다: {missing}")
        return resolved

    def _resolve_value_columns(
        self,
        reference: pd.DataFrame,
        target: pd.DataFrame,
        reference_key_columns: tuple[str, ...],
        preferred_value_columns: tuple[str, ...],
    ) -> tuple[str, ...]:
        preferred = tuple(column for column in preferred_value_columns if column in reference.columns)
        if preferred:
            return preferred

        target_normalized = {normalize_header(column) for column in target.columns}
        key_normalized = {normalize_header(column) for column in reference_key_columns}
        values = []
        for column in reference.columns:
            normalized = normalize_header(column)
            if normalized in key_normalized:
                continue
            if normalized in target_normalized:
                continue
            values.append(column)
        if values:
            return tuple(values)
        return tuple(column for column in reference.columns if normalize_header(column) not in key_normalized)
