"""두 파일을 합칠 때 다른 값과 다르게 적은 기준값을 말없이 지나가지 않는지 확인한다. 자료는 모두 지어낸 것이다."""
import pandas as pd
import pytest

from vhlookup_app.tk_main import skipped_file_notices
from vhlookup_core.consolidation import ConsolidationEngine
from vhlookup_core.normalization import total_row_mask
from vhlookup_core.report import ReportWriter
from vhlookup_core.workbook_diff import WorkbookDiffEngine, WorkbookDiffReportWriter

HEAD = ["사번", "성명", "부서"]


def _save(folder, name, rows):
    path = folder / name
    pd.DataFrame(rows[1:], columns=rows[0]).to_excel(path, index=False)
    return path


def _review(result, folder):
    out = folder / "out.xlsx"
    ReportWriter().write_xlsx(result, out, include_privacy_scan=False)
    return pd.read_excel(out, sheet_name="확인사항", dtype=str).fillna("").to_dict("records")


def _lines(result, folder, kind):
    return [row for row in _review(result, folder) if row["구분"] == kind]


def test_different_value_in_a_shared_column_is_reported_and_both_values_are_kept(tmp_path):
    first = _save(tmp_path, "명단.xlsx", [HEAD, ["A1", "가상일", "총무과"], ["A2", "가상이", "인사과"], ["A3", "가상삼", "감사실"]])
    second = _save(tmp_path, "급여.xlsx", [[*HEAD, "급여"], ["A3", "가상삼", "감사실", 300], ["A1", "가상일", "총무과", 100], ["A2", "가상이", "재무과", 200]])
    result = ConsolidationEngine().merge_files_by_columns([first, second])

    assert list(result.result_frame.columns) == ["사번", "성명", "부서", "부서_급여", "급여"]
    assert result.result_frame["부서"].tolist() == ["총무과", "인사과", "감사실"]
    assert result.result_frame["부서_급여"].tolist() == ["총무과", "재무과", "감사실"]
    line, = _lines(result, tmp_path, "두 파일의 값이 다름")
    assert (line["파일명"], line["원본 행"], line["결과 행"]) == ("명단.xlsx", "3", "3")
    assert "명단.xlsx 3행은 '인사과', 급여.xlsx 4행은 '재무과'" in line["판단 내용"]
    assert any("'부서' 1행" in notice for notice in skipped_file_notices(result))


@pytest.mark.parametrize("options", [{"preferred_base_key_columns": ("사번",)}, "manual"])
def test_different_value_is_reported_when_the_key_or_columns_were_chosen_by_hand(tmp_path, options):
    first = _save(tmp_path, "명단.xlsx", [HEAD, ["A1", "가상일", "총무과"], ["A2", "가상이", "인사과"]])
    second = _save(tmp_path, "급여.xlsx", [[*HEAD, "급여"], ["A1", "가상일", "기획과", 100], ["A2", "가상이", "인사과", 200]])
    if options == "manual":
        options = {"merge_plans_by_file": {str(second): {"base_key_columns": ("사번",), "source_key_columns": ("사번",), "value_columns": ("급여",)}}}
    result = ConsolidationEngine().merge_files_by_columns([first, second], **options)

    line, = _lines(result, tmp_path, "두 파일의 값이 다름")
    assert "'총무과'" in line["판단 내용"] and "'기획과'" in line["판단 내용"]


def test_shared_columns_with_the_same_values_add_nothing(tmp_path):
    first = _save(tmp_path, "명단.xlsx", [["연번", "사번", "기본급", "입사일"], [1, "A1", "1,200,000", "2020-01-02"], [2, "A2", "2,000,000", "2021-03-04"]])
    second = _save(tmp_path, "수당.xlsx", [["연번", "사번", "기본급", "입사일", "수당"], [1, "A2", 2000000, "2021.3.4", 2], [2, "A1", 1200000, "2020.1.2", 1]])
    result = ConsolidationEngine().merge_files_by_columns([first, second])

    assert list(result.result_frame.columns) == ["연번", "사번", "기본급", "입사일", "수당"]
    assert not _lines(result, tmp_path, "두 파일의 값이 다름")


def test_value_missing_in_the_first_file_is_reported_in_one_line(tmp_path):
    first = _save(tmp_path, "명단.xlsx", [HEAD, *[[f"A{i}", f"가상{i}", None if i < 9 else "총무과"] for i in range(12)]])
    second = _save(tmp_path, "급여.xlsx", [[*HEAD, "급여"], *[[f"A{i}", f"가상{i}", "총무과", i] for i in range(12)]])
    line, = _lines(ConsolidationEngine().merge_files_by_columns([first, second]), tmp_path, "두 파일의 값이 다름")

    assert "명단.xlsx 2행은 빈칸, 급여.xlsx 2행은 '총무과'" in line["판단 내용"] and "등 9행" in line["판단 내용"]
    assert line["결과 행"] == "2~10"


def test_people_only_in_the_second_file_keep_their_name(tmp_path):
    first = _save(tmp_path, "명단.xlsx", [HEAD, ["A1", "가상일", "총무과"], ["A2", "가상이", "인사과"], ["A3", "가상삼", "인사과"]])
    second = _save(tmp_path, "급여.xlsx", [[*HEAD, "급여"], ["A1", "가상일", "총무과", 1], ["A2", "가상이", "인사과", 2], ["A3", "가상삼", "인사과", 3], ["A9", "가상구", "감사실", 9]])
    frame = ConsolidationEngine().merge_files_by_columns([first, second]).result_frame

    assert frame.iloc[-1].tolist() == ["A9", "가상구", "감사실", 9]


def test_difference_between_the_second_and_third_file_points_at_those_files(tmp_path):
    first = _save(tmp_path, "명단.xlsx", [["사번", "성명"], ["A1", "가상일"], ["A2", "가상이"], ["A3", "가상삼"]])
    second = _save(tmp_path, "직급.xlsx", [["사번", "직급"], ["A2", "대리"], ["A1", "과장"], ["A3", "사원"]])
    third = _save(tmp_path, "교육.xlsx", [["사번", "직급", "교육명"], ["A1", "차장", "청렴"], ["A2", "대리", "안전"], ["A3", "사원", "보안"]])
    line, = _lines(ConsolidationEngine().merge_files_by_columns([first, second, third]), tmp_path, "두 파일의 값이 다름")

    assert "직급.xlsx 3행은 '과장', 교육.xlsx 2행은 '차장'" in line["판단 내용"]


def test_many_differences_are_listed_up_to_a_limit_and_counted(tmp_path):
    first = _save(tmp_path, "예산.xlsx", [["사번", "금액"], *[[f"A{i}", i] for i in range(400)]])
    second = _save(tmp_path, "집행.xlsx", [["사번", "금액", "비고"], *[[f"A{i}", i + 5000, "가"] for i in range(400)]])
    result = ConsolidationEngine().merge_files_by_columns([first, second])
    lines = _lines(result, tmp_path, "두 파일의 값이 다름")

    assert len(lines) == 301 and "그 밖에 100행" in lines[-1]["판단 내용"]
    assert any("'금액' 400행" in notice for notice in skipped_file_notices(result))


def test_keys_that_differ_only_by_separator_are_named_but_not_joined(tmp_path):
    first = _save(tmp_path, "명단.xlsx", [["사번", "성명"], ["A001", "가상일"], ["A-002", "가상이"], ["A003", "가상삼"], ["A004", "가상사"]])
    second = _save(tmp_path, "급여.xlsx", [["사번", "급여"], ["A001", 100], ["A002", 200], ["A003", 300], ["A004", 400]])
    result = ConsolidationEngine().merge_files_by_columns([first, second])

    line, = _lines(result, tmp_path, "표기만 다른 기준값")
    assert line["원본 행"] == "3" and "'A-002', 급여.xlsx 3행의 'A002'" in line["판단 내용"]
    assert len(result.result_frame) == 5
    assert any("1개" in notice and "하이픈" in notice for notice in skipped_file_notices(result))


def test_separator_twins_leaves_out_keys_it_cannot_tell_apart():
    from vhlookup_core.keys import separator_twins

    keys = lambda *values: pd.Series(values)
    assert separator_twins(keys("A-1", "B 2", "c3"), keys("C3", "A1", "B-2")) == {0: 1, 1: 2, 2: 0}
    assert separator_twins(keys("1-11"), keys("11-1")) == {}
    assert separator_twins(keys("1-11", "111"), keys("111")) == {}
    assert separator_twins(keys("", "A1"), keys("", "A1")) == {}


def test_leading_zero_match_is_reported(tmp_path):
    first = _save(tmp_path, "명단.xlsx", [["사번", "성명"], ["00123", "가상일"], ["10124", "가상이"], ["10125", "가상삼"]])
    second = _save(tmp_path, "급여.xlsx", [["사번", "급여"], [10125, 300], [10124, 200], [123, 100]])
    result = ConsolidationEngine().merge_files_by_columns([first, second], preferred_base_key_columns=("사번",))

    assert result.result_frame["급여"].tolist() == [100, 200, 300]
    line, = _lines(result, tmp_path, "앞자리 0이 다른 기준값")
    assert "명단.xlsx 2행 '00123', 급여.xlsx 4행 '123'" in line["판단 내용"]


def test_duplicate_key_message_shows_how_each_row_was_written(tmp_path):
    first = _save(tmp_path, "명단.xlsx", [["사번", "성명"], ["0123", "가상일"], ["123", "나상일"], ["0200", "가상이"]])
    second = _save(tmp_path, "급여.xlsx", [["사번", "급여"], [123, 100], [200, 200]])
    lines = _lines(ConsolidationEngine().merge_files_by_columns([first, second], preferred_base_key_columns=("사번",)), tmp_path, "기준값 중복")

    assert len(lines) == 2 and all("2행 '0123', 3행 '123'" in line["판단 내용"] for line in lines)


def test_row_merge_names_people_submitted_by_two_files(tmp_path):
    first = _save(tmp_path, "총무.xlsx", [HEAD, ["A1", "가상일", "총무과"], ["A2", "가상이", "총무과"]])
    second = _save(tmp_path, "인사.xlsx", [HEAD, ["A3", "가상삼", "인사과"], ["A2", "가상이", "인사과"]])
    line, = _lines(ConsolidationEngine().consolidate_files([first, second], sort_key_columns=["사번"]), tmp_path, "기준값이 겹치는 행")
    assert "A2(총무.xlsx 3행, 인사.xlsx 3행)" in line["판단 내용"]
    assert not _lines(ConsolidationEngine().consolidate_files([first, second]), tmp_path, "기준값이 겹치는 행")


def test_before_after_check_names_keys_written_differently(tmp_path):
    before = _save(tmp_path, "전.xlsx", [HEAD, ["A001", "가상일", "총무과"], ["A-002", "가상이", "인사과"], ["A003", "가상삼", "감사실"]])
    after = _save(tmp_path, "후.xlsx", [HEAD, ["A001", "가상일", "총무과"], ["A003", "가상삼", "감사실"], ["A002", "가상이", "인사과"]])
    result = WorkbookDiffEngine().compare_files(before, after)
    note, = result.key_notes
    assert (note["전 값"], note["후 값"], note["위치"]) == ("'A-002'", "'A002'", "전 파일 3행 / 후 파일 4행")
    out = WorkbookDiffReportWriter().write_xlsx(result, tmp_path / "out.xlsx")
    assert "기준값 표기" in pd.read_excel(out, sheet_name="확인사항")["구분"].tolist()

    before = _save(tmp_path, "전2.xlsx", [HEAD, ["00123", "가상일", "총무과"], ["00124", "가상이", "인사과"]])
    after = _save(tmp_path, "후2.xlsx", [HEAD, [123, "가상일", "총무과"], [124, "가상이", "인사과"]])
    result = WorkbookDiffEngine().compare_files(before, after)
    note, = result.key_notes
    assert note["상태"] == "앞자리 0만 다름" and "'00123'" in note["전 값"] and "2행은" in note["확인할 점"]
    assert result.summary["changed_cell_count"] == 0


def test_large_lists_in_a_different_order_are_matched_by_the_person_not_the_department(tmp_path):
    count = 2600
    people = list(range(count))
    pd.DataFrame({"사번": [f"A{i:06d}" for i in people], "부서": [f"부서{i % 30}" for i in people]}).to_excel(
        tmp_path / "명단.xlsx", index=False
    )
    people.reverse()
    pd.DataFrame(
        {"사번": [f"A{i:06d}" for i in people], "부서": [f"부서{i % 30}" for i in people], "급여": people}
    ).to_excel(tmp_path / "급여.xlsx", index=False)

    result = ConsolidationEngine().merge_files_by_columns([tmp_path / "명단.xlsx", tmp_path / "급여.xlsx"])

    assert len(result.result_frame) == count
    assert list(result.result_frame["급여"]) == list(range(count))
    assert not result.issues


@pytest.mark.parametrize("kind", [object, "string"])
def test_total_rows_are_found_whatever_type_pandas_gives_text_columns(kind):
    # pandas 3은 글자 열을 object가 아니라 str로 둔다. 놓치면 피벗 총합계가 두 배가 된다.
    frame = pd.DataFrame({"부서": pd.Series(["총무과", "총무과", "합계"], dtype=kind), "금액": [100, 200, 300]})

    assert total_row_mask(frame).tolist() == [False, False, True]


ROSTER = [
    HEAD,
    ["003107", "김가온", "총무과"], ["003215", "이나래", "총무과"], ["003340", "박다솜", "인사과"],
    ["003412", "최라온", "인사과"], ["003555", "김가온", "정보화팀"], ["003601", "정마루", "감사실"],
]
PAY = [["사번", "성명", "지급액"], [3215, "이나래", 215], [3340, "박다솜", 340], [3412, "최라온", 412], [3555, "김가온", 555], [3601, "정마루", 601], [9001, "오바다", 901]]


@pytest.mark.parametrize("number", ["사번", "교번", "직원번호"])
@pytest.mark.parametrize("pay_first", [False, True])
def test_employee_numbers_that_lost_leading_zeros_still_come_before_names(tmp_path, number, pay_first):
    """명단의 '003107'이 급여표에 3107로 적혀 있으면 성명으로 맞춰, 이름이 같은 다른 사람의 급여가 붙었다."""
    roster = _save(tmp_path, "명단.xlsx", [[number, *HEAD[1:]], *ROSTER[1:]])
    pay = _save(tmp_path, "급여.xlsx", PAY)
    result = ConsolidationEngine().merge_files_by_columns([pay, roster] if pay_first else [roster, pay])
    frame = result.result_frame
    paid = {int(key): value for key, value in zip(frame.iloc[:, 0], frame["지급액"]) if pd.notna(value)}
    assert paid == {3215: 215, 3340: 340, 3412: 412, 3555: 555, 3601: 601, 9001: 901}
    assert len(frame) == 7 and not _lines(result, tmp_path, "두 파일의 값이 다름")


def test_name_shared_by_one_person_in_each_file_does_not_beat_the_number(tmp_path):
    """이름이 한 파일 안에서는 겹치지 않아도, 명단의 김가온과 급여표의 김가온은 다른 사람일 수 있다."""
    roster = _save(tmp_path, "명단.xlsx", [HEAD, *[row for row in ROSTER[1:] if row[0] != "003555"]])
    frame = ConsolidationEngine().merge_files_by_columns([roster, _save(tmp_path, "급여.xlsx", PAY)]).result_frame
    assert frame["지급액"].isna().tolist() == [True] + [False] * 6
    assert frame["사번"].astype(str).tolist()[5:] == ["3555", "9001"]


@pytest.mark.parametrize("pay_value", [12, "12"])
def test_values_that_differ_only_by_leading_zeros_in_one_file_are_not_joined(tmp_path, pay_value):
    first = _save(tmp_path, "명단.xlsx", [["사번", "성명"], ["0012", "가상일"], ["12", "나상일"], ["0200", "가상이"]])
    second = _save(tmp_path, "급여.xlsx", [["사번", "급여"], [pay_value, 100], [200, 200]])
    result = ConsolidationEngine().merge_files_by_columns([first, second])

    assert result.result_frame["급여"].fillna(0).tolist() == [0, 0, 200, 100]
    lines = _lines(result, tmp_path, "앞자리 0만 다른 기준값이 여럿")
    assert len(lines) == 3 and all("2행 '0012', 3행 '12'" in line["판단 내용"] and "급여.xlsx) 2행 '12'" in line["판단 내용"] for line in lines)
    assert "값을 붙이지 않은 행이 3개" in "\n".join(skipped_file_notices(result))


def test_number_cell_is_not_matched_to_the_shorter_of_two_numbers(tmp_path):
    """다른 사번에는 0이 없어도 숫자 칸의 12는 '0012'에서 0이 빠진 값일 수 있다. 글자로 적힌 '12'는 그대로 맞춘다."""
    first = _save(tmp_path, "명단.xlsx", [["사번", "성명"], ["0012", "가상일"], ["12", "나상일"], ["10200", "가상이"]])
    for value, expected in ((12, [0, 0, 200, 100]), ("12", [0, 100, 200])):
        second = _save(tmp_path, "급여.xlsx", [["사번", "급여"], [value, 100], [str(10200), 200]])
        assert ConsolidationEngine().merge_files_by_columns([first, second]).result_frame["급여"].fillna(0).tolist() == expected


def test_numbers_written_the_same_in_both_files_are_joined_as_written(tmp_path):
    first = _save(tmp_path, "명단.xlsx", [["사번", "성명"], ["0012", "가상일"], ["12", "나상일"], ["0200", "가상이"]])
    second = _save(tmp_path, "급여.xlsx", [["사번", "급여"], ["12", 100], ["0012", 1200], [200, 200]])
    assert ConsolidationEngine().merge_files_by_columns([first, second]).result_frame["급여"].tolist() == [1200, 100, 200]


def test_leading_zeros_lost_in_a_column_that_is_not_the_key_are_told_in_one_line(tmp_path):
    first = _save(tmp_path, "명단.xlsx", [["성명", "사번"], ["가상일", "000002"], ["가상이", "000003"], ["가상삼", "000004"]])
    second = _save(tmp_path, "급여.xlsx", [["성명", "사번", "급여"], ["가상이", 3, 300], ["가상일", 2, 200], ["가상삼", 9, 400]])
    result = ConsolidationEngine().merge_files_by_columns([first, second], preferred_base_key_columns=("성명",))
    line, = _lines(result, tmp_path, "앞자리 0만 다른 값")
    assert "2행 있어" in line["판단 내용"] and "명단.xlsx 2행 '000002', 급여.xlsx 3행 '2'" in line["판단 내용"]
    different, = _lines(result, tmp_path, "두 파일의 값이 다름")
    assert "'000004'" in different["판단 내용"] and "'9'" in different["판단 내용"]


def test_people_with_the_same_name_are_left_blank_when_only_the_name_can_match(tmp_path):
    first = _save(tmp_path, "명단.xlsx", [["성명", "부서"], ["김가온", "총무과"], ["이나래", "총무과"], ["김가온", "정보화팀"]])
    second = _save(tmp_path, "급여.xlsx", [["성명", "지급액"], ["이나래", 215], ["김가온", 555]])
    result = ConsolidationEngine().merge_files_by_columns([first, second])

    assert result.result_frame["지급액"].fillna(0).tolist() == [0, 215, 0, 555]
    lines = _lines(result, tmp_path, "이름이 같은 사람이 여럿")
    assert len(lines) == 3 and all("2행, 4행" in line["판단 내용"] and "급여.xlsx) 3행" in line["판단 내용"] for line in lines)


@pytest.mark.parametrize("second_number, paid", [("A1", [555, 215, 555]), ("A3", [0, 215, 0, 555])])
def test_same_name_is_joined_when_the_number_shows_it_is_one_person(tmp_path, second_number, paid):
    first = _save(tmp_path, "교육.xlsx", [["사번", "성명", "과정"], ["A1", "김가온", "안전"], ["A2", "이나래", "안전"], [second_number, "김가온", "보안"]])
    second = _save(tmp_path, "급여.xlsx", [["성명", "지급액"], ["이나래", 215], ["김가온", 555]])
    frame = ConsolidationEngine().merge_files_by_columns([first, second]).result_frame
    assert frame["지급액"].fillna(0).tolist() == paid
