from __future__ import annotations

import pandas as pd

from vhlookup_core.header import unique_headers
from vhlookup_core.keys import build_key_series
from vhlookup_core.models import JobResult, KeySpec, ValidationIssue


STATUS_COLUMN = "대조 상태"


class ReconciliationEngine:
    def compare_lists(
        self,
        reference: pd.DataFrame,
        target: pd.DataFrame,
        key_spec: KeySpec,
        reference_label: str = "기준표",
        target_label: str = "대상표",
    ) -> JobResult:
        reference_key_columns = key_spec.reference_key_columns
        target_key_columns = key_spec.target_columns()
        reference_keys = build_key_series(reference, reference_key_columns, key_spec.normalization)
        target_keys = build_key_series(target, target_key_columns, key_spec.normalization)

        reference_keys = reference_keys.reset_index(drop=True)
        target_keys = target_keys.reset_index(drop=True)
        reference_key_set = {key for key in reference_keys if key != ""}
        target_key_set = {key for key in target_keys if key != ""}
        # 앞서 만든 대조 결과를 다시 넣으면 "대조 상태" 열이 이미 있다. 그 열은 이름을 바꿔 남긴다.
        ref, tgt = (frame.rename(columns={STATUS_COLUMN: f"{STATUS_COLUMN}(원본)"}).reset_index(drop=True) for frame in (reference, target))
        for frame in (ref, tgt):
            frame.columns = unique_headers([str(column) for column in frame.columns])

        def pick(frame: pd.DataFrame, mask: pd.Series, status: str) -> pd.DataFrame:
            part = frame[mask].copy()
            part.insert(0, STATUS_COLUMN, status)
            return part

        parts = {
            "only_reference": pick(ref, reference_keys.isin(reference_key_set - target_key_set), f"{reference_label}에만 있음"),
            "only_target": pick(tgt, target_keys.isin(target_key_set - reference_key_set), f"{target_label}에만 있음"),
            "matched": pick(ref, reference_keys.isin(reference_key_set & target_key_set), "양쪽 모두 있음"),
            "blank_reference": pick(ref, reference_keys == "", f"{reference_label} 기준값이 비어 있음"),
            "blank_target": pick(tgt, target_keys == "", f"{target_label} 기준값이 비어 있음"),
        }
        result = pd.concat(list(parts.values()), ignore_index=True, sort=False)

        # 확인사항이 결과표의 맞는 행을 가리키도록 원본 행이 옮겨 간 자리를 적어 둔다.
        reference_places: dict[int, list[int]] = {}
        target_places: dict[int, list[int]] = {}
        places_by_key: dict[str, list[int]] = {}
        position = 0
        for name, part in parts.items():
            for row_index in part.index:
                (target_places if name.endswith("target") else reference_places)[row_index] = [position]
                if name == "matched":
                    places_by_key.setdefault(reference_keys[row_index], []).append(position)
                position += 1
        for row_index, key in target_keys.items():
            if key in places_by_key:
                target_places[row_index] = places_by_key[key]

        issues: list[ValidationIssue] = []

        def add(keys: pd.Series, mask: pd.Series, places: dict[int, list[int]], issue_type: str, message: str) -> None:
            labels = reference.index if keys is reference_keys else target.index
            issues.extend(
                ValidationIssue(
                    issue_type=issue_type,
                    message=message,
                    row_number=int(labels[row_index]) + 2,
                    details={"result_indices": places[row_index]},
                )
                for row_index in keys.index[mask]
            )

        add(reference_keys, reference_keys == "", reference_places, "reference_missing_required_key", f"{reference_label} 키 값이 비어 있습니다.")
        add(target_keys, target_keys == "", target_places, "target_missing_required_key", f"{target_label} 키 값이 비어 있습니다.")
        for keys, places, issue_type, label in (
            (reference_keys, reference_places, "reference_duplicate_key", reference_label),
            (target_keys, target_places, "target_duplicate_key", target_label),
        ):
            add(keys, keys.duplicated(keep=False) & (keys != ""), places, issue_type, f"{label}에 같은 키가 2건 이상 있습니다.")
        add(reference_keys, reference_keys.isin(reference_key_set - target_key_set), reference_places, "missing_in_target", f"{target_label}에 없습니다.")
        add(target_keys, target_keys.isin(target_key_set - reference_key_set), target_places, "missing_in_reference", f"{reference_label}에 없습니다.")

        summary = {
            "reference_rows": len(reference),
            "target_rows": len(target),
            "matched_rows": len(parts["matched"]),
            "missing_in_target_rows": len(parts["only_reference"]),
            "missing_in_reference_rows": len(parts["only_target"]),
            "blank_key_rows": len(parts["blank_reference"]) + len(parts["blank_target"]),
            "issue_count": len(issues),
        }
        return JobResult(result_frame=result, issues=issues, summary=summary)
