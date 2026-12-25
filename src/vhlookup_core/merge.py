from __future__ import annotations

from collections.abc import Collection

import pandas as pd

from vhlookup_core.keys import PairedKeys, build_key_series, pair_keys, separator_twins
from vhlookup_core.models import JobResult, KeySpec, ValidationIssue
from vhlookup_core.normalization import is_blank, normalize_header, normalize_key_value


def is_blank_row(row: pd.Series) -> bool:
    return all(is_blank(value) for value in row)


def _key_text(values: pd.Series) -> str:
    return " / ".join(normalize_key_value(value) for value in values)


class MergeEngine:
    def match_rows(
        self, reference: pd.DataFrame, target: pd.DataFrame, key_spec: KeySpec, paired: PairedKeys | None = None
    ) -> dict[int, int]:
        """대상표의 행마다 짝이 되는 기준표의 행. 기준표에 두 번 나오거나 누구인지 정할 수 없는 기준값은 뺀다."""
        reference_keys, target_keys, undecided = paired or pair_keys(reference, target, key_spec)
        usable = reference_keys[(reference_keys != "") & ~reference_keys.duplicated(keep=False) & ~reference_keys.isin(undecided)]
        rows = {key: int(index) for index, key in usable.items()}
        return {int(index): rows[key] for index, key in target_keys.items() if key in rows}

    def merge_lookup(
        self,
        reference: pd.DataFrame,
        target: pd.DataFrame,
        key_spec: KeySpec,
        value_columns: list[str] | tuple[str, ...],
        output_suffix: str = "_from_reference",
        include_unmatched_reference: bool = False,
        shared_columns: dict[str, str] | None = None,
        paired: PairedKeys | None = None,
    ) -> JobResult:
        """shared_columns는 양쪽에 다 있는 열(기준표 이름: 대상표 이름). 기준표에만 있는 행을 더할 때 그 칸을 채운다.

        paired는 이미 구한 pair_keys의 결과. 같은 두 표에서 다시 구하지 않으려고 받는다.
        """
        missing_values = [column for column in value_columns if column not in reference.columns]
        if missing_values:
            raise KeyError(f"Missing reference value columns: {missing_values}")

        ref_key_columns = key_spec.reference_key_columns
        target_key_columns = key_spec.target_columns()
        if len(ref_key_columns) != len(target_key_columns):
            raise ValueError("기준표와 대상표의 키 컬럼 수가 같아야 합니다.")
        reference_keys, target_keys, undecided = paired or pair_keys(reference, target, key_spec)
        # 정하지 못한 기준값마다 양쪽의 행과 적힌 모양. 확인사항에 어느 행인지 적는다.
        undecided_rows: dict[str, dict[str, list[tuple[int, str]]]] = {key: {"target_rows": [], "reference_rows": []} for key in undecided}
        for frame, columns, keys, side in (
            (target, target_key_columns, target_keys, "target_rows"),
            (reference, ref_key_columns, reference_keys, "reference_rows"),
        ):
            chosen = keys[keys.isin(undecided)]
            texts = build_key_series(frame.loc[chosen.index], columns)
            for (row_index, key), text in zip(chosen.items(), texts):
                undecided_rows[key][side].append((int(row_index), text.replace("\x1f", " / ")))
        reference_loose_key_lookup = self._build_loose_key_lookup(reference, ref_key_columns, reference_keys)

        issues: list[ValidationIssue] = []
        reference_with_key = reference.copy()
        target_with_key = target.copy()
        reference_with_key["__vh_key"] = reference_keys
        target_with_key["__vh_key"] = target_keys

        duplicate_reference_keys = set(
            reference_with_key.loc[
                reference_with_key["__vh_key"].duplicated(keep=False) & (reference_with_key["__vh_key"] != ""),
                "__vh_key",
            ]
        )
        duplicate_target_keys = set(
            target_with_key.loc[
                target_with_key["__vh_key"].duplicated(keep=False) & (target_with_key["__vh_key"] != ""),
                "__vh_key",
            ]
        )

        if not include_unmatched_reference:  # 아래에서 행을 더하면 그때 행마다 알린다.
            self._append_duplicate_issues(
                issues,
                reference_with_key,
                duplicate_reference_keys,
                "reference_duplicate_key",
                "같은 키가 기준표에 2건 이상 존재합니다.",
            )
        self._append_duplicate_issues(
            issues,
            target_with_key,
            {key for key in duplicate_target_keys if undecided.get(key) != "same_name_unclear"},
            "target_duplicate_key",
            "같은 키가 대상표에 2건 이상 존재합니다.",
            undecided,
        )

        unique_reference = reference_with_key[
            ~reference_with_key["__vh_key"].isin(duplicate_reference_keys | set(undecided))
            & (reference_with_key["__vh_key"] != "")
        ].copy()
        attach_columns = ["__vh_key", *value_columns]
        lookup_frame = unique_reference.loc[:, attach_columns].copy()
        rename_map = self.output_column_names(value_columns, target.columns, output_suffix)
        output_value_columns = list(rename_map.values())
        lookup_frame = lookup_frame.rename(columns=rename_map)

        result = target_with_key.merge(lookup_frame, on="__vh_key", how="left", sort=False)
        reference_key_set = set(unique_reference["__vh_key"])
        target_key_set = set(target_with_key["__vh_key"])
        duplicate_reference_key_set = duplicate_reference_keys
        twins = separator_twins(target_keys, reference_keys)

        for row_index, key in target_with_key["__vh_key"].items():
            row_number = int(row_index) + 2
            if key == "":
                issues.append(
                    ValidationIssue(
                        issue_type="missing_required_key",
                        message="대상표 키 값이 비어 있습니다.",
                        row_number=row_number,
                        details={"result_indices": [int(row_index)], "result_columns": output_value_columns},
                    )
                )
            elif key in undecided:
                issues.append(
                    ValidationIssue(
                        issue_type=undecided[key],
                        message="앞자리 0만 다른 기준값이 여럿이라 어느 것과 같은지 정할 수 없어 비워 두었습니다."
                        if undecided[key] == "leading_zero_unclear"
                        else "이름이 같은 사람이 대상표에 여럿이라 누구의 값인지 정할 수 없어 비워 두었습니다.",
                        row_number=row_number,
                        details={**undecided_rows[key], "result_indices": [int(row_index)], "result_columns": output_value_columns},
                    )
                )
            elif key in duplicate_reference_key_set:
                issues.append(
                    ValidationIssue(
                        issue_type="reference_duplicate_key_blocked",
                        message="기준표 중복 키로 인해 자동 병합하지 않았습니다.",
                        row_number=row_number,
                        details={"result_indices": [int(row_index)], "result_columns": output_value_columns},
                    )
                )
            elif key not in reference_key_set:
                mismatch = self._find_format_mismatch(
                    key,
                    target_with_key.loc[row_index, list(target_key_columns)].tolist(),
                    reference_loose_key_lookup,
                )
                if row_index in twins:
                    twin_index = twins[row_index]
                    texts = [_key_text(target.loc[row_index, list(target_key_columns)]), _key_text(reference.loc[twin_index, list(ref_key_columns)])]
                    issues.append(
                        ValidationIssue(
                            issue_type="key_separator_differs",
                            message=f"기준값 '{texts[0]}', 기준표의 '{texts[1]}': 공백이나 하이픈, 대소문자만 달라 짝을 짓지 않았습니다.",
                            row_number=row_number,
                            details={
                                "twin_index": twin_index,
                                "key_texts": texts,
                                "result_indices": [int(row_index)],
                                "result_columns": output_value_columns,
                            },
                        )
                    )
                elif mismatch:
                    issues.append(
                        ValidationIssue(
                            issue_type="format_mismatch",
                            message="값 형식이 달라 매칭에 실패했습니다.",
                            row_number=row_number,
                            details={**mismatch, "result_indices": [int(row_index)], "result_columns": output_value_columns},
                        )
                    )
                else:
                    issues.append(
                        ValidationIssue(
                            issue_type="match_failed",
                            message="기준표에 없습니다.",
                            row_number=row_number,
                            details={"result_indices": [int(row_index)], "result_columns": output_value_columns},
                        )
                    )

        if include_unmatched_reference:
            shared_columns = shared_columns or {}
            reference_only_columns = [
                str(column)
                for column in target.columns
                if str(column).strip() and str(column) not in {*target_key_columns, *shared_columns.values()}
            ]
            reference_only_rows: list[dict[object, object]] = []
            # 중복 키와 빈 키는 짝을 정할 수 없을 뿐 자료는 있으므로 결과에 행으로 남긴다.
            for row_index, row in reference_with_key.iterrows():
                key = row["__vh_key"]
                duplicated = key in duplicate_reference_keys or key in undecided
                if key != "" and key in target_key_set and not duplicated:
                    continue
                if key == "" and is_blank_row(row[list(reference.columns)]):
                    continue
                output_row = {column: pd.NA for column in result.columns}
                output_row["__vh_key"] = key
                for reference_key_column, target_key_column in zip(ref_key_columns, target_key_columns):
                    if target_key_column in output_row:
                        output_row[target_key_column] = row[reference_key_column]
                for reference_column, output_column in [*shared_columns.items(), *rename_map.items()]:
                    output_row[output_column] = row[reference_column]
                reference_only_rows.append(output_row)
                if not key:
                    issue_type = "reference_blank_key"
                    message = "붙일 파일의 기준값이 비어 있어 짝을 찾지 못하고 행만 추가했습니다."
                elif key in undecided:
                    issue_type = undecided[key]
                    message = "대상표의 어느 행과 같은 대상인지 정할 수 없어 행만 추가했습니다."
                elif key in target_key_set:
                    issue_type = "reference_duplicate_added"
                    message = "붙일 파일에 같은 기준값이 여러 건이라 짝을 정하지 못하고 행만 추가했습니다."
                else:
                    issue_type = "reference_only_unmatched"
                    message = "붙일 파일에는 있지만 대상표에 해당 기준값이 없어 행을 추가했습니다."
                issues.append(
                    ValidationIssue(
                        issue_type=issue_type,
                        message=message,
                        row_number=len(result) + len(reference_only_rows) + 1,
                        details={
                            "reference_index": int(row_index),
                            **undecided_rows.get(key, {}),
                            "result_indices": [len(result) + len(reference_only_rows) - 1],
                            "source_key": key,
                            "result_columns": reference_only_columns,
                        },
                    )
                )
            if reference_only_rows:
                result = pd.concat(
                    [result, pd.DataFrame(reference_only_rows, columns=result.columns)],
                    ignore_index=True,
                )

        result = result.drop(columns=["__vh_key"])
        summary = {
            "target_rows": len(target),
            "reference_rows": len(reference),
            "matched_rows": int(target_keys.isin(reference_key_set).sum()),
            "reference_only_rows": len(result) - len(target_with_key),
            "issue_count": len(issues),
        }
        return JobResult(result_frame=result, issues=issues, summary=summary)

    def _append_duplicate_issues(
        self,
        issues: list[ValidationIssue],
        frame: pd.DataFrame,
        duplicate_keys: set[str],
        issue_type: str,
        message: str,
        undecided: Collection[str] = (),
    ) -> None:
        if not duplicate_keys:
            return
        same_key_rows: dict[str, list[int]] = {}
        for row_index, key in frame["__vh_key"].items():
            if key in duplicate_keys:
                same_key_rows.setdefault(key, []).append(int(row_index))
        for row_index, key in frame["__vh_key"].items():
            if key in duplicate_keys:
                # 결과표는 대상표의 행 순서를 따른다. 기준표의 행 번호로 결과 행을 찾으면 다른 사람에게 표시된다.
                place = (
                    {"result_indices": [int(row_index)], "same_key_indices": same_key_rows[key], "attached": key not in undecided}
                    if issue_type == "target_duplicate_key"
                    else {"reference_index": int(row_index), "result_indices": []}
                )
                issues.append(
                    ValidationIssue(
                        issue_type=issue_type,
                        message=message,
                        row_number=int(row_index) + 2,
                        details=place,
                    )
                )

    def _find_format_mismatch(
        self,
        key: str,
        target_values: list[object],
        reference_loose_key_lookup: dict[str, str],
    ) -> dict[str, str] | None:
        target_loose = "\x1f".join(normalize_key_value(value, "loose_numeric") for value in target_values)
        if target_loose == "":
            return None
        reference_key = reference_loose_key_lookup.get(target_loose)
        if reference_key and reference_key != key:
            return {"target_key": key, "reference_key": reference_key}
        return None

    def _build_loose_key_lookup(
        self,
        reference: pd.DataFrame,
        reference_key_columns: tuple[str, ...],
        reference_keys: pd.Series,
    ) -> dict[str, str]:
        loose_keys = build_key_series(reference, reference_key_columns, normalization="loose_numeric")
        lookup: dict[str, str] = {}
        for loose_key, exact_key in zip(loose_keys, reference_keys):
            if loose_key == "" or exact_key == "":
                continue
            lookup.setdefault(str(loose_key), str(exact_key))
        return lookup

    def output_column_names(
        self,
        value_columns: list[str] | tuple[str, ...],
        target_columns: pd.Index,
        output_suffix: str,
    ) -> dict[str, str]:
        """대상표에 이미 있는 이름과 겹치지 않게 결과 열 이름을 정한다."""
        used = {str(column) for column in target_columns}
        # '소속 부서' 옆에 '소속부서'가 붙으면 어느 파일의 열인지 알 수 없다.
        same_titles = {normalize_header(column) for column in target_columns}
        names: dict[str, str] = {}
        for column in value_columns:
            name = str(column)
            if name in used or normalize_header(name) in same_titles:
                name = f"{column}{output_suffix}"
            number = 2
            while name in used:
                name = f"{column}{output_suffix}_{number}"
                number += 1
            used.add(name)
            names[column] = name
        return names
