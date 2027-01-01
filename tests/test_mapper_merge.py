import pandas as pd

from vhlookup_core.keys import KeyProfile, KeyRecommender, review_key_pair
from vhlookup_core.mapper import ColumnMapper
from vhlookup_core.merge import MergeEngine
from vhlookup_core.models import KeySpec


def test_column_mapper_uses_korean_synonyms():
    mapping = ColumnMapper().map_columns(
        source_headers=["직원번호", "이름", "소속"],
        target_headers=["사번", "성명", "부서"],
    )

    assert mapping.target_to_source == {"사번": "직원번호", "성명": "이름", "부서": "소속"}
    assert not mapping.unmapped_targets


def test_perfect_first_named_key_wins_ties_without_profiling_unrelated_columns(monkeypatch):
    reference = pd.DataFrame({"사번": ["A", "B"], "순번": [1, 2], "금액": [10, 20]})
    target = pd.DataFrame({"직원번호": ["B", "A"], "순번": [2, 1], "비고": ["x", "y"]})
    profiled = []
    original = KeyProfile.from_column

    def profile(series):
        profiled.append(series.name)
        return original(series)

    monkeypatch.setattr(KeyProfile, "from_column", staticmethod(profile))
    candidate, = KeyRecommender().recommend(reference, target)
    assert candidate.reference_columns == ("사번",)
    assert candidate.target_columns == ("직원번호",)
    assert candidate.score == 1.0
    assert profiled == ["사번", "직원번호"]


def test_near_perfect_named_key_still_checks_for_better_data_match():
    reference = pd.DataFrame({"사번": range(100), "가": range(500, 600)})
    target = pd.DataFrame({"직원번호": range(1, 101), "Z": range(500, 600)})

    candidate, = KeyRecommender().recommend(reference, target)
    assert candidate.reference_columns == ("가",)
    assert candidate.target_columns == ("Z",)


def test_duplicate_first_key_does_not_prevent_composite_recommendation():
    frame = pd.DataFrame({"사번": [*range(99), 0], "지급월": [1] * 99 + [2]})
    candidates = KeyRecommender().recommend(frame, frame)
    assert candidates[0].reference_columns == ("사번", "지급월")
    assert candidates[0].duplicate_ratio_reference == 0
    assert candidates[1].duplicate_ratio_reference == 0.02


def test_merge_lookup_reports_format_mismatch_and_missing_match():
    reference = pd.DataFrame(
        {
            "사번": ["123", "124"],
            "부서": ["총무", "인사"],
        }
    )
    target = pd.DataFrame(
        {
            "사번": ["123", "00124", "999"],
            "성명": ["홍길동", "김영희", "이철수"],
        }
    )

    result = MergeEngine().merge_lookup(
        reference=reference,
        target=target,
        key_spec=KeySpec(reference_key_columns=("사번",)),
        value_columns=["부서"],
    )

    assert result.result_frame.loc[0, "부서"] == "총무"
    assert pd.isna(result.result_frame.loc[1, "부서"])
    assert {issue.issue_type for issue in result.issues} >= {"format_mismatch", "match_failed"}
    missing_issue = next(issue for issue in result.issues if issue.issue_type == "match_failed")
    assert missing_issue.details["result_columns"] == ["부서"]


def test_merge_lookup_can_use_loose_numeric_keys():
    reference = pd.DataFrame(
        {
            "사번": ["00123", "00124"],
            "부서": ["총무", "인사"],
        }
    )
    target = pd.DataFrame(
        {
            "직원번호": ["123", "00124"],
            "성명": ["홍길동", "김영희"],
        }
    )

    result = MergeEngine().merge_lookup(
        reference=reference,
        target=target,
        key_spec=KeySpec(
            reference_key_columns=("사번",),
            target_key_columns=("직원번호",),
            normalization="loose_numeric",
        ),
        value_columns=["부서"],
    )

    assert result.result_frame["부서"].tolist() == ["총무", "인사"]
    assert not result.issues


def test_merge_lookup_blocks_duplicate_reference_keys():
    reference = pd.DataFrame(
        {
            "사번": ["123", "123"],
            "부서": ["총무", "인사"],
        }
    )
    target = pd.DataFrame({"사번": ["123"], "성명": ["홍길동"]})

    result = MergeEngine().merge_lookup(
        reference=reference,
        target=target,
        key_spec=KeySpec(reference_key_columns=("사번",)),
        value_columns=["부서"],
    )

    assert pd.isna(result.result_frame.loc[0, "부서"])
    assert "reference_duplicate_key" in {issue.issue_type for issue in result.issues}
    assert "reference_duplicate_key_blocked" in {issue.issue_type for issue in result.issues}


def test_merge_lookup_never_attaches_blank_reference_key():
    reference = pd.DataFrame({"id": [None], "value": [99]})
    target = pd.DataFrame({"id": [None]})

    result = MergeEngine().merge_lookup(
        reference=reference,
        target=target,
        key_spec=KeySpec(reference_key_columns=("id",)),
        value_columns=["value"],
    )

    assert pd.isna(result.result_frame.loc[0, "value"])
    assert "missing_required_key" in {issue.issue_type for issue in result.issues}


def test_key_review_exposes_blank_duplicate_and_unmatched_base_rows():
    reference = pd.DataFrame({"id": ["A", "A", "B", None]})
    target = pd.DataFrame({"id": ["A", "C", None]})

    review = review_key_pair(reference, target, KeySpec(reference_key_columns=("id",)))

    assert review["duplicate_reference_rows"] == 2
    assert review["blank_reference_rows"] == 1
    assert review["unmatched_target_keys"] == 1
    assert review["match_rate"] == 0.5


def test_mapper_preserves_overlapping_synonym_groups_and_tie_order():
    mapper = ColumnMapper()
    mapping = mapper.map_columns(["DEPT", "제출기관"], ["부서명"])
    assert mapping.target_to_source == {"부서명": "DEPT"}
    assert mapping.confidence_by_target == {"부서명": 0.94}
    assert len(mapping.warnings) == 1
    # Sharing a synonym does not make two unrelated groups interchangeable.
    assert mapper.map_columns(["DEPT"], ["제출기관"]).unmapped_targets == ("제출기관",)


def test_composite_lookup_keeps_unmatched_order_and_source_rows():
    reference = pd.DataFrame({
        "번호": ["010", "011", "012", "013", "013", None],
        "월": ["01", "02", "03", "04", "04", "05"],
        "금액": [10, 11, 12, 13, 14, 15],
    })
    target = pd.DataFrame({
        "id": ["011", "10", "013", None],
        "month": ["02", "1", "04", "05"],
        "금액": [100, 200, 300, 400],
    })
    result = MergeEngine().merge_lookup(
        reference, target, KeySpec(("번호", "월"), ("id", "month")),
        ["금액"], output_suffix="_추가", include_unmatched_reference=True,
    )
    assert result.result_frame["id"].fillna("").tolist() == ["011", "10", "013", "", "010", "012"]
    assert result.result_frame["금액_추가"].dropna().tolist() == [11, 10, 12]
    assert result.result_frame["금액"].iloc[4:].isna().all()
    assert [issue.issue_type for issue in result.issues] == [
        "reference_duplicate_key", "reference_duplicate_key", "format_mismatch",
        "reference_duplicate_key_blocked", "missing_required_key",
        "reference_only_unmatched", "reference_only_unmatched",
    ]
    assert result.issues[2].details["reference_key"] == "010\x1f01"
    assert [(i.row_number, i.details["source_row_number"]) for i in result.issues[-2:]] == [(6, 2), (7, 4)]
