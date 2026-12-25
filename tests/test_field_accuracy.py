from datetime import datetime
from time import perf_counter
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from openpyxl import load_workbook
import pandas as pd
import pytest

from vhlookup_app.tk_main import LocalApp, error_text, load_table, pivot_notices, skipped_file_notices
from vhlookup_cli.main import main as command_line
from vhlookup_core.admin_tools import AdminWorkbookTools
from vhlookup_core.consolidation import ConsolidationEngine
from vhlookup_core.header import HeaderDetector, unique_headers
from vhlookup_core.horizontal import HorizontalTableEngine
from vhlookup_core.loader import ExcelLoader
from vhlookup_core.mapper import ColumnMapper
from vhlookup_core.merge import MergeEngine
from vhlookup_core.models import JobResult, KeySpec, SheetData, ValidationIssue
from vhlookup_core.normalization import only_notation_differs, total_row_mask
from vhlookup_core.organization_order import OrganizationOrderSorter
from vhlookup_core.privacy import PHONE_RE, RRN_RE, PrivacyScanner
from vhlookup_core.privacy_masking import PrivacyMaskingEngine
from vhlookup_core.reconciliation import ReconciliationEngine
from vhlookup_core.report import ReportWriter
from vhlookup_core.validation import SOURCE_FILE, SOURCE_ROW, SOURCE_SHEET, ValidationEngine, ValidationProfile
from vhlookup_core.workbook_diff import WorkbookDiffEngine, WorkbookDiffReportWriter, write_batch_diffs


def _xlsx(path, rows):
    pd.DataFrame(rows).to_excel(path, header=False, index=False)
    return path


def _changed(result):
    if result.diff_frame.empty:
        return set()
    changed = result.diff_frame[result.diff_frame["상태"] == "값 다름"]
    return set(zip(changed["비교 기준"], changed["컬럼명"]))


def test_diff_reports_time_change_on_same_day(tmp_path):
    before = _xlsx(tmp_path / "b.xlsx", [["사번", "출근일시"], ["1", datetime(2026, 12, 1, 9)], ["2", datetime(2026, 12, 2)]])
    after = _xlsx(tmp_path / "a.xlsx", [["사번", "출근일시"], ["1", datetime(2026, 12, 1, 18)], ["2", datetime(2026, 12, 2)]])

    result = WorkbookDiffEngine().compare_files(before, after)

    assert _changed(result) == {("1", "출근일시")}
    row = result.diff_frame.iloc[0]
    assert (row["전 값"], row["후 값"]) == ("2026-12-01 09:00:00", "2026-12-01 18:00:00")


def test_two_line_header_keeps_blank_first_column_in_place():
    sheet = SheetData(
        name="s",
        frame=pd.DataFrame(
            [[None, "사번", "성명", "수당", "수당"], [None, None, None, "본봉", "직급"], [None, "11", "가", 100, 10]],
            dtype=object,
        ),
    )
    detector = HeaderDetector()

    table = detector.apply(sheet, detector.detect(sheet))

    assert table.loc[0, "사번"] == "11"
    assert table.loc[0, "수당_직급"] == 10


def test_merge_keeps_reference_rows_with_duplicate_or_blank_keys():
    target = pd.DataFrame({"사번": ["1", "2"], "성명": ["가", "나"]})
    reference = pd.DataFrame({"사번": ["1", "3", "3", None, None], "교육명": ["안전", "청렴", "보안", "인권", None]})

    result = MergeEngine().merge_lookup(
        reference, target, KeySpec(reference_key_columns=("사번",)), ["교육명"], include_unmatched_reference=True
    )

    assert result.result_frame["교육명"].dropna().tolist() == ["안전", "청렴", "보안", "인권"]
    assert len(result.result_frame) == 5
    assert result.summary["matched_rows"] == 1
    assert result.summary["reference_only_rows"] == 3
    assert [issue.row_number for issue in result.issues if issue.issue_type == "reference_blank_key"] == [6]


def test_first_data_row_is_not_read_as_second_header_line():
    detector = HeaderDetector()
    rows = [
        [["사번", "성명", None], ["001", "가", "미이수"], ["002", "나", "이수"]],
        [["성명", "부서", None], ["가", "인사", "정규직"], ["나", "인사", "계약직"]],
        [["사번", "성명", "금액", "금액"], ["A1", "가", 100, 200], ["A2", "나", 300, 400]],
    ]
    for frame in rows:
        sheet = SheetData(name="s", frame=pd.DataFrame(frame, dtype=object))
        detection = detector.detect(sheet)
        table = detector.apply(sheet, detection)

        assert detection.header_row_count == 1
        assert len(table) == 2
        assert len(table.columns) == len(frame[0])


def test_column_without_title_on_the_right_keeps_its_values():
    sheet = SheetData(
        name="s",
        frame=pd.DataFrame(
            [["사번", "성명", "부서", "금액", None, None], ["1", "가", "인사", 100, None, "환수대상"], ["2", "나", "인사", 200, None, None]],
            dtype=object,
        ),
    )
    detector = HeaderDetector()

    table = detector.apply(sheet, detector.detect(sheet))

    assert list(table.columns) == ["사번", "성명", "부서", "금액", "Column 6"]
    assert table["Column 6"].tolist()[0] == "환수대상"


def test_exact_column_name_wins_over_similar_name_listed_first():
    mapping = ColumnMapper().map_columns(["사번", "직급"], ["사번", "직위", "직급"])

    assert mapping.target_to_source == {"사번": "사번", "직급": "직급"}


def test_columns_with_different_numbers_are_not_matched_by_name():
    mapping = ColumnMapper().map_columns(["사번", "11월", "2026년 예산"], ["사번", "1월", "2025년 예산"])

    assert mapping.target_to_source == {"사번": "사번"}


def test_duplicate_reference_rows_stay_even_when_base_has_the_key():
    base = pd.DataFrame({"사번": ["1", "2"], "성명": ["가", "나"]})
    reference = pd.DataFrame({"사번": ["1", "1", "2"], "교육명": ["청렴", "보안", "안전"]})

    result = MergeEngine().merge_lookup(reference, base, KeySpec(("사번",)), ["교육명"], include_unmatched_reference=True)

    assert result.result_frame["교육명"].dropna().tolist() == ["안전", "청렴", "보안"]
    assert result.summary["reference_only_rows"] == 2
    assert [issue.issue_type for issue in result.issues].count("reference_duplicate_added") == 2


def test_attached_column_never_takes_an_existing_name():
    base = pd.DataFrame({"사번": ["1"], "금액": [100], "금액_9월": [110]})
    reference = pd.DataFrame({"사번": ["2"], "금액": [200]})

    frame = (
        MergeEngine()
        .merge_lookup(reference, base, KeySpec(("사번",)), ["금액"], output_suffix="_9월", include_unmatched_reference=True)
        .result_frame
    )

    assert list(frame.columns) == ["사번", "금액", "금액_9월", "금액_9월_2"]
    assert frame["금액_9월_2"].tolist()[1] == 200


def test_diff_workbook_lists_only_differences_and_saves_composite_keys(tmp_path):
    before = pd.DataFrame({"사번": ["1", "2", "3"], "지급월": ["7월", "7월", "7월"], "직위": ["가", "나", "다"], "금액": [1, 2, 3]})
    after = pd.DataFrame({"사번": ["1", "2", "4"], "지급월": ["7월", "7월", "7월"], "직급": ["가", "나", "라"], "금액": [1, 9, 4]})
    before.to_excel(tmp_path / "전.xlsx", index=False)
    after.to_excel(tmp_path / "후.xlsx", index=False)

    result = WorkbookDiffEngine().compare_files(tmp_path / "전.xlsx", tmp_path / "후.xlsx", key_columns=("사번", "지급월"))
    path = WorkbookDiffReportWriter().write_xlsx(result, tmp_path / "결과.xlsx")

    review = pd.read_excel(path, sheet_name="확인사항", dtype=str).fillna("")
    rows = review[review["구분"] == "행 추가/누락"]
    assert rows["비교 기준"].tolist() == ["3 / 7월", "4 / 7월"]
    assert "전 파일에만" in rows["확인할 점"].iloc[0] and "후 파일에만" in rows["확인할 점"].iloc[1]
    assert review[review["구분"] == "값 변경"]["비교 기준"].tolist() == ["2 / 7월"]
    assert review[review["구분"] == "컬럼 연결"]["컬럼명"].tolist() == ["직위 / 직급"]
    summary = review[review["구분"] == "점검 요약"]
    assert not summary["상태"].str.contains("[a-z]").any()
    assert not summary["후 값"].str.contains(str(tmp_path), regex=False).any()


def test_first_employee_stays_when_amount_columns_repeat():
    rows = [["성명", "금액", "금액"], ["홍길동", 100, 200], ["김철수", 300, 400]]
    sheet = SheetData("s", pd.DataFrame(rows, dtype=object))
    detector = HeaderDetector()

    frame = detector.apply(sheet, detector.detect(sheet))

    assert frame["성명"].tolist() == ["홍길동", "김철수"]


def test_same_values_do_not_join_different_months(tmp_path):
    pd.DataFrame({"사번": ["1", "2"], "1월": [100, 200]}).to_excel(tmp_path / "전.xlsx", index=False)
    pd.DataFrame({"사번": ["1", "2"], "11월": [100, 200]}).to_excel(tmp_path / "후.xlsx", index=False)

    result = WorkbookDiffEngine().compare_files(tmp_path / "전.xlsx", tmp_path / "후.xlsx", key_columns=("사번",))

    assert "1월" not in result.before_to_after
    assert (result.summary["before_only_column_count"], result.summary["after_only_column_count"]) == (1, 1)


def test_text_that_looks_like_missing_value_is_kept(tmp_path):
    rows = [["사번", "성명"], ["NA", "NULL"], ["2", None]]
    xlsx = _xlsx(tmp_path / "a.xlsx", rows)
    csv = tmp_path / "a.csv"
    csv.write_text("사번,성명\nNA,NULL\n2,\n", encoding="utf-8")

    for path in (xlsx, csv):
        frame = ExcelLoader().load(path).sheets[0].frame
        assert frame.iloc[1].tolist() == ["NA", "NULL"]
        assert pd.isna(frame.iloc[2, 1])


def test_many_issues_find_their_rows_in_one_pass():
    # 오류마다 결과 전체를 훑으면 3,000건에 5초 가까이 걸린다.
    count = 3000
    frame = pd.DataFrame({SOURCE_ROW: range(2, count + 2), SOURCE_FILE: "급여.xlsx", SOURCE_SHEET: "급여"})
    issues = [ValidationIssue("numeric_value_invalid", "숫자 오류", file_name="급여.xlsx", sheet_name="급여", row_number=row) for row in range(2, count + 2)]
    issues += [
        ValidationIssue("x", "파일만 앎", file_name="급여.xlsx", row_number=5),
        ValidationIssue("x", "다른 파일", file_name="명부.xlsx", row_number=5),
        ValidationIssue("x", "행을 모름", file_name="급여.xlsx"),
    ]

    started = perf_counter()
    found = [issue.details.get("result_indices") for issue in ConsolidationEngine()._attach_result_indices(frame, issues)]

    assert perf_counter() - started < 1
    assert found[:count] == [[index] for index in range(count)]
    assert found[count:] == [[3], None, None]


def test_long_text_without_email_is_scanned_quickly():
    started = perf_counter()
    records = PrivacyScanner().scan_frame(pd.DataFrame({"비고": ["가" * 30000, "문의: gildong.hong@example.go.kr"]}))

    assert perf_counter() - started < 1
    assert [record["점검 유형"] for record in records if record["발견 기준"].startswith("이메일")] == ["이메일 패턴"]


def test_pivot_adds_numbers_when_row_and_value_are_the_same_column():
    frame = pd.DataFrame({"금액": [100, 100, 200], "월": ["1월", "1월", "2월"]})
    tools = AdminWorkbookTools()

    single = tools.build_pivot_summary(frame, row_column="금액", value_column="금액", aggregation="합계").pivot_frame
    crossed = tools.build_pivot_summary(frame, row_column="월", column_column="금액", value_column="금액", aggregation="합계").pivot_frame

    assert single.set_index("금액")["금액_합계"].astype(float).to_dict() == {"100": 200, "200": 200, "합계": 400}
    assert float(crossed[crossed["월"] == "합계"]["합계"].iloc[0]) == 400


def test_automatic_names_skip_names_already_in_the_file():
    assert unique_headers(["금액", "금액", "금액__2"]) == ["금액", "금액__3", "금액__2"]
    assert unique_headers(["금액__2", "금액", "금액", "금액"]) == ["금액__2", "금액", "금액__3", "금액__4"]
    assert AdminWorkbookTools()._unique_column_names(["금액", "금액", "금액_2"]) == ["금액", "금액_3", "금액_2"]


def test_csv_with_title_line_and_quoted_commas_is_read(tmp_path):
    path = tmp_path / "명단.csv"
    path.write_bytes('직원 명단\r\n사번,성명,금액\r\n0012,"홍길동, 팀장","1,200,000"\r\n'.encode("cp949"))

    frame = ExcelLoader().load(path).sheets[0].frame

    assert frame.shape == (3, 3)
    assert frame.iloc[2].tolist() == ["0012", "홍길동, 팀장", "1,200,000"]


def test_text_starting_with_equals_stays_text_and_control_characters_do_not_stop_saving(tmp_path):
    before, after = tmp_path / "전.csv", tmp_path / "후.csv"
    before.write_bytes("사번,비고\r\n0001,==합계==\r\n0002,정상\r\n".encode("cp949"))
    after.write_bytes("사번,비고\r\n0001,==합계==\r\n0002,평가\v확정\x01\r\n".encode("cp949"))

    result = WorkbookDiffEngine().compare_files(before, after)
    sheet = load_workbook(WorkbookDiffReportWriter().write_xlsx(result, tmp_path / "결과.xlsx"))["후파일_메모"]

    assert (sheet["B2"].value, sheet["B2"].data_type) == ("==합계==", "s")
    assert sheet["B3"].value == "평가 확정"


@pytest.mark.parametrize(
    ("typed", "expected"),
    [("급여.csv", "급여.xlsx"), ("2026.12 급여", "2026.12 급여.xlsx"), ("결과.xlsx", "결과.xlsx")],
)
def test_renamed_save_path_keeps_the_name_and_asks_before_overwriting(tmp_path, typed, expected):
    window = SimpleNamespace(output_dir=tmp_path)
    (tmp_path / expected).write_text("기존 파일", encoding="utf-8")
    with (
        patch("vhlookup_app.tk_main.filedialog.asksaveasfilename", return_value=str(tmp_path / typed)),
        patch("vhlookup_app.tk_main.messagebox.askyesno", side_effect=[False, True]) as ask,
    ):
        first = LocalApp._ask_save_path_or_none(window, "저장", "결과")
        second = LocalApp._ask_save_path_or_none(window, "저장", "결과")

    renamed = typed != expected
    assert first == (None if renamed else tmp_path / expected)
    assert second == tmp_path / expected
    assert ask.call_count == (2 if renamed else 0)


def test_source_file_is_never_overwritten(tmp_path):
    source = _xlsx(tmp_path / "명단.xlsx", [["부서", "성명"], ["인사", "가"], ["총무", "나"]])
    before = source.read_bytes()
    window = SimpleNamespace(output_dir=tmp_path)
    with (
        patch(
            "vhlookup_app.tk_main.filedialog.asksaveasfilename",
            side_effect=[str(tmp_path / "명단.XLSX"), str(tmp_path / "결과.xlsx")],
        ),
        patch("vhlookup_app.tk_main.messagebox.showwarning") as warned,
    ):
        chosen = LocalApp._ask_save_path_or_none(window, "저장", "결과", (source,))

    assert chosen == tmp_path / "결과.xlsx"
    assert "원본 파일입니다" in warned.call_args.args[1]
    with pytest.raises(ValueError, match="원본 파일에는 저장하지 않습니다"):
        AdminWorkbookTools().write_split_workbook(source, source, "부서")
    assert source.read_bytes() == before


def test_failed_save_keeps_the_previous_result(tmp_path):
    path = _xlsx(tmp_path / "결과.xlsx", [["성명"], ["가"]])
    before = path.read_bytes()

    with pytest.raises(ValueError, match="파일을 나눠 실행하세요"):
        ReportWriter().write_xlsx(
            JobResult(result_frame=pd.DataFrame({"번호": range(1_048_576)})), path, include_privacy_scan=False
        )

    assert path.read_bytes() == before
    assert [item.name for item in tmp_path.iterdir()] == ["결과.xlsx"]


@pytest.mark.parametrize("month", [None, "월"])
def test_total_rows_in_the_source_are_not_added_twice(tmp_path, month):
    source = _xlsx(
        tmp_path / "인원.xlsx",
        [["연번", "부서", "월", "인원"], [1, "인사", "1월", 2], [2, "총무", "1월", 3], ["합 계", None, None, 5]],
    )
    output = tmp_path / "요약.xlsx"

    result = AdminWorkbookTools().write_pivot_workbook(source, output, "부서", month, "인원", "합계")

    book = load_workbook(output)
    assert [[row[0].value, row[-1].value] for row in book["피벗요약"].iter_rows(min_row=2)] == [
        ["총무", 3], ["인사", 2], ["합계", 5],
    ]
    first = [cell.value for cell in book["확인사항"][2]]
    assert result.total_row_count == 1
    assert first[0] == "뺀 합계 행" and "인원=5" in first[2]


def test_sheet_of_totals_only_is_still_summarised():
    frame = pd.DataFrame({"구분": ["합계", "합계"], "월": ["1월", "2월"], "인원": [2, 3]})

    result = AdminWorkbookTools().build_pivot_summary(frame, "구분", "월", "인원", "합계")

    assert result.pivot_frame.values.tolist() == [["합계(원본)", 2, 3, 5], ["합계", 2, 3, 5]]


def test_merge_sorts_numbers_and_text_by_size(tmp_path):
    first = _xlsx(tmp_path / "1.xlsx", [["사번", "성명"], [10, "가"], [2, "나"], ["임시-1", "다"]])
    second = _xlsx(tmp_path / "2.xlsx", [["사번", "성명"], ["3", "라"], [None, "마"]])

    merged = ConsolidationEngine().consolidate_files([first, second], sort_key_columns=["사번"]).result_frame

    assert merged["성명"].tolist() == ["나", "라", "가", "다", "마"]


def test_contact_far_down_the_column_is_masked(tmp_path):
    rows = [["접수번호", "비고"]] + [[str(i), "해당 없음"] for i in range(1, 301)]
    rows[300][1] = "010-1234-5678로 회신"
    path = _xlsx(tmp_path / "명단.xlsx", rows)

    masked = PrivacyMaskingEngine().mask_file(path).masked_frame

    assert set(masked["비고"].iloc[299]) == {"*"}
    assert masked["접수번호"].iloc[299] == "300"


@pytest.mark.parametrize(
    ("pattern", "text", "found"),
    [
        (PHONE_RE, "010 1234 5678", True),
        (PHONE_RE, "02)123-4567", True),
        (PHONE_RE, "+82-10-1234-5678", True),
        (PHONE_RE, "연락처010-1234-5678로", True),
        (PHONE_RE, "0001234567", False),
        (PHONE_RE, "문서번호 2026-1234-5678", False),
        (RRN_RE, "900101 1234567", True),
        (RRN_RE, "주민번호900101-1234567입니다", True),
        (RRN_RE, "12900101-1234567", False),
    ],
)
def test_contact_formats_people_type(pattern, text, found):
    assert bool(pattern.search(text)) is found


def test_short_phone_titles_are_found_but_counts_of_calls_are_not():
    frame = pd.DataFrame({"전화": ["1012345678"], "HP": ["1012345678"], "휴대전화": ["1012345678"], "전화민원 건수": ["3"]})

    assert set(PrivacyMaskingEngine().detect_maskable_columns(frame)) == {"전화", "HP", "휴대전화"}
    assert {record["컬럼명"] for record in PrivacyScanner().scan_frame(frame)} == {"전화", "HP", "휴대전화"}


@pytest.mark.parametrize(
    ("title", "values", "kind"),
    [
        ("신청인", ["김가상", "이가상"], "이름"),
        ("작성자", ["김가상", None], "이름"),
        ("평가자 1", ["김가상"], "이름"),
        ("대표자명", ["김가상"], "이름"),
        ("EMP_NAME", ["Kim Gasang"], "이름"),
        ("운전면허번호", ["11-26-123456-01"], "운전면허번호"),
        ("사원번호", ["2026001"], "식별번호"),
        ("통장번호", ["110123456789"], "계좌번호"),
        ("출생연도", [1990], "생년월일"),
        ("평가자1 (종합평가)", ["우수"], None),
        ("대상자", [12, 30], None),
        ("대상자", ["해당", "비해당"], None),
        ("배우자", ["Y", "N"], None),
        ("직원 수", [5], None),
        ("운전면허 종류", ["1종 보통"], None),
        ("course_name", ["기초 교육"], None),
    ],
)
def test_titles_that_point_to_a_person_are_masked(title, values, kind):
    frame = pd.DataFrame({title: values})

    found = PrivacyMaskingEngine().detect_maskable_columns(frame)

    assert found == ({title: [kind]} if kind else {})
    if kind not in (None, "식별번호"):
        assert PrivacyScanner().scan_frame(frame)


@pytest.mark.parametrize(
    ("column", "value", "shown"),
    [
        ("사번", 20230015, "20230015"),
        ("연도", 2026, "2026"),
        ("지급월", 202612, "202612"),
        ("입사일", 20230102, "20230102"),
        ("급여", 3500000, "3,500,000"),
        ("인원", 1200, "1,200"),
        ("1월", 1234567.5, "1,234,567.5"),
        ("합계", 98765432.0, "98,765,432"),
    ],
)
def test_preview_does_not_split_numbers_that_are_not_amounts(column, value, shown):
    lines = []
    text = SimpleNamespace(configure=lambda **_: None, delete=lambda *_: None, insert=lambda _place, line: lines.append(line), see=lambda _place: None)
    window = SimpleNamespace(_format_preview_value=lambda *cell: LocalApp._format_preview_value(None, *cell))

    LocalApp._write_preview_text(window, text, pd.DataFrame({column: [value]}))

    assert lines[-1].split()[-1] == shown


def test_missing_row_in_a_diff_shows_every_column(tmp_path):
    head = ["사번", *[f"항목{i}" for i in range(1, 15)], "퇴직사유"]
    rows = [[f"A{i}", *[f"값{i}-{k}" for k in range(1, 15)], "계약만료"] for i in range(1, 5)]
    before = _xlsx(tmp_path / "전.xlsx", [head, *rows])
    after = _xlsx(tmp_path / "후.xlsx", [head[:-1], *[row[:-1] for row in rows[:3]]])
    output = tmp_path / "결과.xlsx"

    WorkbookDiffReportWriter().write_xlsx(WorkbookDiffEngine().compare_files(before, after), output)

    review = pd.read_excel(output, sheet_name="확인사항")
    missing = review.loc[review["상태"] == "후 파일에 행 없음", "전 값"].iloc[0]
    assert "항목14=값4-14" in missing and "퇴직사유=계약만료" in missing


def test_mask_screen_suggests_columns_from_the_whole_file(tmp_path):
    path = _xlsx(tmp_path / "명단.xlsx", [["접수번호", "비고"]] + [[str(i), "없음"] for i in range(400)] + [["400", "a.b@example.go.kr"]])
    asked = []
    window = SimpleNamespace(
        _ask_file_or_none=lambda _title: path,
        _run_with_progress=lambda _label, job, on_done: on_done(job(lambda *_: None)),
        _choose_mask_columns_dialog=lambda columns, detected: asked.append((columns, detected)),
    )
    window._mask_chosen_columns = lambda *found: LocalApp._mask_chosen_columns(window, *found)

    LocalApp.quick_privacy_mask(window)

    assert asked == [(["접수번호", "비고"], {"비고": ["이메일"]})]


def test_same_named_files_from_two_folders_are_told_apart(tmp_path):
    for folder in ("1본부", "2본부", "3본부"):
        (tmp_path / folder).mkdir()
    files = [
        _xlsx(tmp_path / "1본부/제출.xlsx", [["사번", "성명", "금액"], ["A1", "김가상", 100], ["A2", "이가상", 200]]),
        _xlsx(tmp_path / "2본부/제출.xlsx", [["사번", "성명"], ["B1", "박가상"], ["B2", "최가상"]]),
        tmp_path / "3본부/제출.xlsx",
    ]
    files[2].write_text("깨진 파일", encoding="utf-8")

    result = ConsolidationEngine().consolidate_files(files)
    found = {issue.issue_type: issue for issue in result.issues}

    assert found["column_present_in_other_file"].file_name == "2본부/제출.xlsx"
    assert found["column_present_in_other_file"].details["result_indices"] == [2, 3]
    assert found["file_processing_failed"].file_name == "3본부/제출.xlsx"

    _xlsx(files[1], [["사번", "금액"], ["A1", 150], ["A2", 250]])
    merged = ConsolidationEngine().merge_files_by_columns(files[:2])
    assert list(merged.result_frame.columns) == ["사번", "성명", "금액", "금액_2본부/제출"]


def test_folder_merge_skips_files_excel_leaves_while_a_workbook_is_open(tmp_path):
    _xlsx(tmp_path / "가부서.xlsx", [["사번", "금액"], ["1", 10], ["2", 20]])
    _xlsx(tmp_path / "나부서.xlsx", [["사번", "금액"], ["3", 30], ["4", 40]])
    (tmp_path / "~$가부서.xlsx").write_bytes(b"\x07user")

    result = ConsolidationEngine().consolidate_folder(tmp_path)

    assert len(result.result_frame) == 4
    assert result.issues == []


@pytest.mark.parametrize(
    ("name", "content", "words"),
    [
        ("급여.xls", b"\xd0\xcf\x11\xe0", ("급여.xls", "예전 엑셀 형식", ".xlsx")),
        ("급여.xlsx", b"\xd0\xcf\x11\xe0" + b"\0" * 600, ("암호", "다른 이름으로 저장")),
        ("급여.xlsx", b"<## DRM FILE ##>" + b"\0" * 600, ("문서 보안", "다른 이름으로 저장")),
        ("급여.csv", "사번,성명\r\n1,가\r\n".encode("utf-16"), ("글자", "CSV UTF-8")),
        ("급여.hwpx", b"PK\3\4", ("엑셀(.xlsx, .xlsm)과 CSV",)),
    ],
)
def test_unreadable_file_says_what_to_do(tmp_path, name, content, words):
    path = tmp_path / name
    path.write_bytes(content)

    with pytest.raises(ValueError) as caught:
        ExcelLoader().load(path)

    assert name in str(caught.value)
    assert all(word in str(caught.value) for word in words)


def test_locked_output_file_says_to_close_excel():
    locked = PermissionError(13, "Permission denied", "C:/결과/급여대조.xlsx")

    assert error_text(locked).startswith("파일을 읽거나 저장하지 못했습니다: 급여대조.xlsx. 엑셀에서 열려 있으면 닫고")
    assert error_text(KeyError("기준열을 찾지 못했습니다: 사번")) == "기준열을 찾지 못했습니다: 사번"


def _three_departments(folder):
    first = _xlsx(folder / "가부서.xlsx", [["사번", "금액"], ["1", 10], ["2", 20]])
    locked = folder / "나부서.xlsx"
    locked.write_bytes(b"\xd0\xcf\x11\xe0" + b"\0" * 600)
    return first, locked, _xlsx(folder / "다부서.xlsx", [["사번", "부서"], ["1", "인사"], ["2", "예산"]])


def test_file_left_out_of_a_merge_is_reported_first(tmp_path):
    result = ConsolidationEngine().consolidate_files(list(_three_departments(tmp_path)))
    review = pd.read_excel(ReportWriter().write_xlsx(result, tmp_path / "결과.xlsx"), sheet_name="확인사항", dtype=str)

    assert review.loc[0, ["구분", "파일명"]].tolist() == ["파일 처리 실패", "나부서.xlsx"]
    assert "결과에서 빠졌습니다" in review.loc[0, "판단 내용"] and "암호" in review.loc[0, "판단 내용"]
    assert skipped_file_notices(result)[0] == "파일 3개 가운데 1개가 결과에서 빠졌습니다."


def test_column_merge_stops_when_the_base_file_cannot_be_read(tmp_path):
    first, locked, last = _three_departments(tmp_path)

    with pytest.raises(ValueError, match="기준이 되는 첫 파일.*나부서.xlsx"):
        ConsolidationEngine().merge_files_by_columns([locked, first, last])

    result = ConsolidationEngine().merge_files_by_columns([first, locked, last], preferred_base_key_columns=("사번",))
    assert result.result_frame["부서"].tolist() == ["인사", "예산"]
    assert [issue.file_name for issue in result.issues if issue.severity == "error"] == ["나부서.xlsx"]


@pytest.mark.parametrize("notices", [[], ["파일 3개 가운데 1개가 결과에서 빠졌습니다.", "- 나부서.xlsx"]])
def test_finish_message_mentions_files_left_out(tmp_path, notices):
    window = SimpleNamespace(root=MagicMock(), status=MagicMock(), log_insert=MagicMock(), open_folder=MagicMock())
    window.root.after = lambda _delay, again: again()
    with patch.multiple("vhlookup_app.tk_main", Toplevel=MagicMock(), ttk=MagicMock(), StringVar=MagicMock(), messagebox=MagicMock()):
        from vhlookup_app.tk_main import messagebox

        LocalApp._run_with_progress(window, "행 방향 파일 합치기", lambda _progress: [tmp_path / "결과.xlsx"], notices=notices)

    shown = messagebox.showwarning if notices else messagebox.showinfo
    assert shown.call_count == 1 and all(line in shown.call_args.args[1] for line in ["행 방향 파일 합치기 작업을 마쳤", *notices])
    assert (messagebox.showinfo if notices else messagebox.showwarning).call_count == 0


def _book(path, sheets):
    """시트가 여럿인 파일. sheets는 {시트 이름: 행 목록}이다."""
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for name, rows in sheets.items():
            pd.DataFrame(rows).to_excel(writer, sheet_name=name, header=False, index=False)
    return path


def _month(count, amount=100):
    return [["사번", "성명", "급여"], *[[f"A{number:03d}", f"가상{number}", amount + number] for number in range(1, count + 1)]]


def test_diff_compares_sheets_with_the_same_name(tmp_path):
    before = _book(tmp_path / "전.xlsx", {"1월": _month(3), "2월": _month(2)})
    after = _book(tmp_path / "후.xlsx", {"1월": _month(3), "2월": _month(5, 900)})

    result = WorkbookDiffEngine().compare_files(before, after)

    assert (result.summary["before_sheet"], result.summary["after_sheet"]) == ("1월", "1월")
    assert _changed(result) == set() and result.summary["added_row_count"] == 0
    review = pd.read_excel(WorkbookDiffReportWriter().write_xlsx(result, tmp_path / "결과.xlsx"), sheet_name="확인사항", dtype=str)
    assert review.loc[0, "구분"] == "비교하지 않은 시트" and "2월" in review.loc[0, "확인할 점"]


def test_diff_uses_the_month_both_files_have(tmp_path):
    before = _book(tmp_path / "전.xlsx", {"1월": _month(3), "2월": _month(2)})
    after = _book(tmp_path / "후.xlsx", {"2월": _month(2)})

    result = WorkbookDiffEngine().compare_files(before, after)

    assert (result.summary["before_sheet"], result.summary["after_sheet"]) == ("2월", "2월")
    assert _changed(result) == set() and result.summary["missing_row_count"] == 0


def test_cover_sheet_with_the_same_name_is_not_compared(tmp_path):
    before = _book(tmp_path / "전.xlsx", {"Sheet1": _month(3)})
    after = _book(tmp_path / "후.xlsx", {"Sheet1": [["2026년 급여 자료"], ["작성: 인사팀"]], "Sheet2": _month(3)})

    result = WorkbookDiffEngine().compare_files(before, after)

    assert result.summary["after_sheet"] == "Sheet2" and _changed(result) == set()
    assert "sheet_notice" not in result.summary


def test_row_merge_uses_the_same_month_and_tells_what_was_left_out(tmp_path):
    first = _book(tmp_path / "가부서.xlsx", {"1월": _month(3), "2월": _month(2)})
    second = _book(tmp_path / "나부서.xlsx", {"1월": _month(3), "2월": _month(5, 900)})

    result = ConsolidationEngine().consolidate_files([first, second])

    assert result.result_frame["급여"].tolist() == [101, 102, 103] * 2
    left_out = [(issue.file_name, issue.sheet_name) for issue in result.issues if issue.issue_type == "sheet_left_out"]
    assert left_out == [("가부서.xlsx", "1월"), ("나부서.xlsx", "1월")]
    shown = "\n".join(skipped_file_notices(result))
    assert "나부서.xlsx" in shown and "2월" in shown and "여러 시트 합치기" in shown


def test_row_numbers_are_those_of_the_original_file(tmp_path):
    rows = [["2026년 급여 현황"], [None], ["사번", "성명", "급여"], ["A001", "가상1", 101], ["A002", "가상2", 102], [None], ["A003", "가상3", 103]]
    before = _xlsx(tmp_path / "전.xlsx", rows)
    after = _xlsx(tmp_path / "후.xlsx", [*rows[:4], *rows[5:6], ["A003", "가상3", 999], ["A004", "가상4", 104]])

    result = WorkbookDiffEngine().compare_files(before, after)

    found = {row["비교 기준"]: (row["전 파일 행"], row["후 파일 행"]) for row in result.row_frame.to_dict("records")}
    assert found == {"A001": (4, 4), "A002": (5, ""), "A003": (7, 6), "A004": ("", 7)}
    output = WorkbookDiffReportWriter().write_xlsx(result, tmp_path / "결과.xlsx")
    review = pd.read_excel(output, sheet_name="확인사항", dtype=str)
    assert review.loc[review["구분"] == "값 변경", "위치"].tolist() == ["후 파일 6행 급여 열"]
    assert review.loc[review["상태"] == "후 파일에 행 없음", ["전 값", "위치"]].iloc[0].tolist() == ["사번=A002; 성명=가상2; 급여=102", "전 파일 5행"]
    sheet = load_workbook(output)["후파일_메모"]
    assert [sheet.cell(row, 1).value for row in range(2, 6)] == ["A001", "A003", "A004", "A002"]
    assert sheet["C3"].comment is not None and sheet["A4"].fill.fgColor.rgb.endswith("BFDBFE") and sheet["A5"].font.strike

    merged = ConsolidationEngine().consolidate_files([before], sort_key_columns=["사번"])
    cleaned = AdminWorkbookTools().clean_file(before)
    assert cleaned.result_frame["원본 행 번호"].tolist() == [4, 5, 7]
    assert len(merged.result_frame) == 3


def test_validation_points_at_the_original_row(tmp_path):
    path = _xlsx(tmp_path / "제출.xlsx", [["제출 자료"], ["기관코드", "기관명", "제출일", "금액"], ["K1", "가기관", "2026-12-01", 10], [None], ["K2", "나기관", "2026-12-02", "열"]])

    result = ConsolidationEngine().consolidate_files([path], template="school_submission_consolidation")

    assert [issue.row_number for issue in result.issues if issue.issue_type == "numeric_value_invalid"] == [5]


@pytest.mark.parametrize(
    "before, after, same",
    [
        ("1,200,000", 1200000, True),
        ("1,200,000", 1200001, False),
        ("△1,200", -1200, True),
        ("4.50", 4.5, True),
        ("2026.12.1", datetime(2026, 12, 1), True),
        ("20261201", datetime(2026, 12, 1), True),
        ("2026-12-01", datetime(2026, 12, 1, 9), False),
        ("1,2", 12, False),
        ("00123", 123, False),
        ("1.10", "1.1", False),
        ("2026.10", 2026.1, False),
    ],
)
def test_diff_tells_notation_from_value(tmp_path, before, after, same):
    before = _xlsx(tmp_path / "전.xlsx", [["사번", "성명", "값"], ["A1", "가상1", before], ["A2", "가상2", "가"]])
    after = _xlsx(tmp_path / "후.xlsx", [["사번", "성명", "값"], ["A1", "가상1", after], ["A2", "가상2", "가"]])

    result = WorkbookDiffEngine().compare_files(before, after)

    assert _changed(result) == (set() if same else {("A1", "값")})
    assert result.summary["notation_only_cell_count"] == (1 if same and before != after else 0)


def test_numbers_and_dates_are_read_strictly():
    frame = pd.DataFrame({"부서": ["인사", "인사", "예산"], "금액": ["1,200", "1,2", "△300"]})
    pivot = AdminWorkbookTools().build_pivot_summary(frame, "부서", None, "금액", "합계")

    assert pivot.invalid_rows["금액"].tolist() == ["1,2"]
    assert dict(zip(pivot.pivot_frame["부서"], pivot.pivot_frame["금액_합계"])) == {"인사": 1200, "예산": -300, "합계": 900}
    assert only_notation_differs(0.1 + 0.2, 0.3)

    dates = pd.DataFrame({"제출일": ["2026-12-01", "2026.12.02", "2026년 12월 3일", 20261204, 20260230, "2026.2.30", 46000]})
    issues = ValidationEngine().validate_frame(dates, ValidationProfile(date_columns=("제출일",)))
    assert [issue.row_number for issue in issues] == [6, 7, 8]


def test_every_single_sheet_tool_tells_which_sheets_it_did_not_use(tmp_path):
    path = _book(tmp_path / "급여.xlsx", {"1월": _month(3), "2월": _month(2), "작성요령": [["모든 칸을 채우세요."]]})
    tools = AdminWorkbookTools()
    said = [
        tools.write_split_workbook(path, tmp_path / "나눔.xlsx", "성명").left_out_message,
        tools.clean_file(path).issues[0].message,
        OrganizationOrderSorter().sort_file(path, "성명", ["가상3"], tools.load_table).issues[0].message,
    ]
    PrivacyMaskingEngine().write_xlsx(path, tmp_path / "가림.xlsx", ["성명"], notices=said)
    load_table(path, notices=said)

    assert len(said) == 5 and all("'2월'" in message and "작성요령" not in message for message in said)
    assert load_table(_book(tmp_path / "한시트.xlsx", {"1월": _month(3)}), notices=said).shape == (3, 3) and len(said) == 5


def test_preview_and_full_run_choose_the_same_sheet(tmp_path):
    path = _book(tmp_path / "급여.xlsx", {"1월": _month(260), "2월": _month(400), "양식": _month(1)})

    assert len(load_table(path)) == 260 and len(load_table(path, max_rows=250)) == 249


def test_column_merge_points_to_the_file_and_row_with_the_problem(tmp_path):
    base, pay, third, output = (tmp_path / name for name in ("명단.xlsx", "급여.xlsx", "교육.xlsx", "결과.xlsx"))
    pd.DataFrame(
        [["2026년 명단", None], ["사번", "성명"], ["A001", "가상1"], ["A002", "가상2"], ["A003", "가상3"], ["A003", "가상3"], [None, "가상5"]]
    ).to_excel(base, index=False, header=False)
    pd.DataFrame({"사번": ["A003", "A003", "A001", "A009"], "급여": [300, 333, 100, 900]}).to_excel(pay, index=False)
    pd.DataFrame({"사번": ["A001", "A002", "A003", "A009"], "교육": ["이수", "이수", "이수", "이수"]}).to_excel(third, index=False)

    def review(files):
        ReportWriter().write_xlsx(ConsolidationEngine().merge_files_by_columns(files), output, include_privacy_scan=False)
        table = pd.read_excel(output, sheet_name="확인사항", dtype=str).fillna("")
        return [tuple(row) for row in table[["구분", "파일명", "원본 행", "결과 행"]].itertuples(index=False) if row[2]]

    assert sorted(review([base, pay])) == sorted(
        [
            ("기준값 중복", "명단.xlsx", "5", "4"),
            ("기준값 중복", "명단.xlsx", "6", "5"),
            ("중복이라 붙이지 않음", "명단.xlsx", "5", "4"),
            ("중복이라 붙이지 않음", "명단.xlsx", "6", "5"),
            ("짝이 없음", "명단.xlsx", "4", "3"),
            ("기준값이 빈 행", "명단.xlsx", "7", "6"),
            ("중복 기준값 행 추가", "급여.xlsx", "2", "7"),
            ("중복 기준값 행 추가", "급여.xlsx", "3", "8"),
            ("한쪽 파일에만 있는 행", "급여.xlsx", "5", "9"),
        ]
    )
    notes = {row[0].value: [cell.comment.text for cell in row if cell.comment] for row in load_workbook(output)["결과"].iter_rows(min_row=2, max_row=3)}
    assert notes["A001"] == []
    assert [text.split("\n")[0] for text in notes["A002"]] == ["확인 필요: 짝이 없음"]

    # 둘째 파일에서 온 행의 문제는 둘째 파일의 행으로 적고, 첫 파일의 중복은 파일마다 되풀이하지 않는다.
    found = review([base, pay, third])
    assert found.count(("기준값 중복", "명단.xlsx", "5", "4")) == 1
    assert ("기준값 중복", "급여.xlsx", "2", "7") in found


def test_order_sort_review_is_written_in_korean(tmp_path):
    result = OrganizationOrderSorter().sort_frame(
        pd.DataFrame({"부서": ["총무", "인사"]}), "부서", ["인사"], metadata={"file_name": "명단.xlsx", "sheet_name": "명단"}
    )
    review = pd.read_excel(ReportWriter().write_xlsx(result, tmp_path / "결과.xlsx"), sheet_name="확인사항", dtype=str).fillna("")

    row = review[review["구분"] == "순서 정렬"].iloc[0]
    assert (row["파일명"], row["시트명"], row["기준/컬럼"]) == ("명단.xlsx", "명단", "부서")
    assert "총무" not in row["확인할 점"] and "순서에 없는 값 1개" in row["확인할 점"]
    assert not [text for text in review["기준/컬럼"] if text.isascii() and text]


@pytest.mark.parametrize(
    "title, value, personal",
    [
        ("사유발생일", "2026-12-01", False),
        ("발생년월", "2026-12", False),
        ("wage", 3500000, False),
        ("비고", "사유발생일 2026-12-01", False),
        ("비고", "2026-12-01 생산부 발령", False),
        ("비고", "2026.12.1 생활안전교육", False),
        ("생년월일", "1990-01-02", True),
        ("출생일", "1990-01-02", True),
        ("employee_age", 30, True),
        ("EmployeeAge", 30, True),
        ("phonenumber", "내선", True),
        ("비고", "1990.1.2생입니다", True),
        ("비고", "생일 1990-01-02", True),
    ],
)
def test_words_inside_other_words_are_not_personal_information(title, value, personal):
    frame = pd.DataFrame({title: [value]})

    assert bool(PrivacyMaskingEngine().detect_maskable_columns(frame)) is personal
    assert bool(PrivacyScanner().scan_frame(frame)) is personal


def test_first_person_is_not_left_in_the_title_line(tmp_path):
    source = _xlsx(tmp_path / "명단.xlsx", [["홍가상", "010-1111-2222", "총무과"], ["김가상", "010-3333-4444", "인사과"], ["박가상", "010-5555-6666", "인사과"]])
    notices = []
    output = PrivacyMaskingEngine().write_xlsx(source, tmp_path / "가림.xlsx", notices=notices)

    cells = [str(cell.value) for sheet in load_workbook(output) for row in sheet.iter_rows() for cell in row]
    assert not [text for text in cells if "010" in text]
    assert len(notices) == 1 and "제목" in notices[0] and "다시 실행" in notices[0]


def test_command_line_does_not_write_over_the_files_it_reads(tmp_path, capsys):
    source = _xlsx(tmp_path / "명단.xlsx", [["사번", "성명"], ["A1", "가상1"]])
    other = _xlsx(tmp_path / "급여.xlsx", [["사번", "급여"], ["A1", 100]])
    before = source.read_bytes()

    for command in (
        ["lookup", "--reference", str(other), "--target", str(source)],
        ["reconcile", "--reference", str(source), "--target", str(other)],
        ["consolidate", "--folder", str(tmp_path)],
        ["inspect", "--path", str(source)],
        ["horizontal", "--file", str(source)],
    ):
        with pytest.raises(SystemExit):
            command_line([*command, "--out", str(source)])
        assert "원본 파일에는 저장하지 않습니다" in capsys.readouterr().err
    assert source.read_bytes() == before


def test_reconciliation_keeps_every_row_and_marks_the_right_one():
    # 앞서 만든 대조 결과를 다시 대조하면 "대조 상태" 열이 이미 있다.
    left = pd.DataFrame({"대조 상태": ["전"] * 4, "사번": ["A1", "", "A3", "A4"], "성명": ["갑", "을", "병", "정"]})
    right = pd.DataFrame({"사번": ["A4", "A9", "", "A4"], "성명": ["정", "무", "기", "정"]})
    result = ReconciliationEngine().compare_lists(left, right, KeySpec(("사번",)))
    frame = result.result_frame

    assert dict(zip(frame["성명"], frame["대조 상태"])) == {
        "갑": "기준표에만 있음", "병": "기준표에만 있음", "무": "대상표에만 있음", "정": "양쪽 모두 있음",
        "을": "기준표 기준값이 비어 있음", "기": "대상표 기준값이 비어 있음",
    }
    marked = {(issue.issue_type, frame["성명"].iloc[index]) for issue in result.issues for index in issue.details["result_indices"]}
    assert marked == {
        ("reference_missing_required_key", "을"), ("target_missing_required_key", "기"), ("target_duplicate_key", "정"),
        ("missing_in_target", "갑"), ("missing_in_target", "병"), ("missing_in_reference", "무"),
    }


@pytest.mark.parametrize(
    "rows, title, values",
    [
        ([["사번"], ["A1"], ["A2"]], "사번", ["A1", "A2"]),
        ([["2026년 12월 교육 대상자"], ["사번"], ["A1"], ["A2"]], "사번", ["A1", "A2"]),
        ([["항목명"], ["사번"], ["성명"]], "항목명", ["사번", "성명"]),
        ([["홍가상"], ["김가상"]], "홍가상", ["김가상"]),
    ],
)
def test_one_column_list_keeps_its_title(tmp_path, rows, title, values):
    frame = load_table(_xlsx(tmp_path / "명단.xlsx", rows))

    assert list(frame.columns) == [title]
    assert frame[title].tolist() == values


def test_command_line_compares_lists_that_have_only_the_key(tmp_path):
    left = _xlsx(tmp_path / "명단.xlsx", [["사번"], ["A1"], ["A2"], ["A3"]])
    right = _xlsx(tmp_path / "이수.xlsx", [["사번"], ["A2"], ["A3"], ["A4"]])
    output = tmp_path / "대조.xlsx"
    command_line(["reconcile", "--reference", str(left), "--target", str(right), "--out", str(output)])

    frame = pd.read_excel(output, sheet_name="결과")
    assert dict(zip(frame["사번"], frame["대조 상태"])) == {"A1": "기준표에만 있음", "A4": "대상표에만 있음", "A2": "양쪽 모두 있음", "A3": "양쪽 모두 있음"}


def test_command_line_does_not_swap_in_another_column(tmp_path, capsys):
    pay = _xlsx(tmp_path / "급여.xlsx", [["사번", "급여", "연락처"], ["A1", 100, "내선 1"]])
    people = _xlsx(tmp_path / "명단.xlsx", [["사번", "성명"], ["A1", "가상1"]])
    output = tmp_path / "결과.xlsx"

    with pytest.raises(SystemExit):
        command_line(["lookup", "--reference", str(pay), "--target", str(people), "--values", "급여액", "--out", str(output)])
    message = capsys.readouterr().err
    assert "급여액" in message and "급여, 연락처" in message
    assert not output.exists()


def test_diff_stops_when_the_previewed_key_does_not_hold_for_the_whole_file(tmp_path):
    rows = [[f"A{number:03d}", f"가상{number}", 100 + number] for number in range(1, 31)]
    rows.insert(28, list(rows[27]))  # 원본 29행과 30행이 같은 사번
    before = _xlsx(tmp_path / "전.xlsx", [["사번", "성명", "급여"], *rows])
    after = _xlsx(tmp_path / "후.xlsx", [["사번", "성명", "급여"], ["A999", "새사람", 1], *rows])
    preview = WorkbookDiffEngine().compare_files(before, after, max_rows_per_file=20)
    assert preview.key_columns == ("사번",)

    with pytest.raises(ValueError) as caught:
        WorkbookDiffEngine().compare_files(before, after, expected_key_columns=preview.key_columns)
    message = str(caught.value)
    assert "사번" in message and "전 파일 29행, 30행" in message and "후 파일 30행, 31행" in message


def test_diff_matches_by_id_when_the_table_has_total_rows(tmp_path):
    def table(rows):
        part = [["총무과", *row] for row in rows[:3]] + [["총무과", None, "소계", sum(row[2] for row in rows[:3])]]
        part += [["인사과", *row] for row in rows[3:]] + [["인사과", None, "소계", sum(row[2] for row in rows[3:])]]
        return [["부서", "사번", "성명", "급여"], *part, [None, None, "합계", sum(row[2] for row in rows)]]

    # 동명이인이 있어 성명으로는 맞출 수 없다.
    people = [["A1", "김가상", 100], ["A2", "이가상", 200], ["A3", "김가상", 300], ["A4", "박가상", 400], ["A5", "최가상", 500]]
    before = _xlsx(tmp_path / "전.xlsx", table(people))
    after = _xlsx(tmp_path / "후.xlsx", table([people[1], people[0], people[2], people[4], ["A4", "박가상", 450]]))

    for keys in (None, ("사번",)):
        result = WorkbookDiffEngine().compare_files(before, after, key_columns=keys)
        assert result.key_columns == ("사번",)
        changed = result.diff_frame[["비교 기준", "컬럼명", "전 값", "후 값"]].astype(str).values.tolist()
        assert changed == [["A4", "급여", "400", "450"], ["인사과 소계", "급여", "900", "950"], ["합계", "급여", "1500", "1550"]]
        assert set(result.row_frame["상태"]) == {"양쪽 모두 있음"}


def test_pivot_of_two_unique_columns_stops_before_filling_the_memory():
    frame = pd.DataFrame({"신청번호": [f"A{i}" for i in range(1200)], "접수번호": [f"B{i}" for i in range(1200)], "부서": [f"제{i % 5}과" for i in range(1200)]})
    started = perf_counter()

    with pytest.raises(ValueError, match="'접수번호'에 서로 다른 값이 1,200개"):
        AdminWorkbookTools().build_pivot_summary(frame, "신청번호", "접수번호")

    assert perf_counter() - started < 1
    assert AdminWorkbookTools().build_pivot_summary(frame, "접수번호", "부서").pivot_frame.shape == (1201, 7)


@pytest.mark.parametrize(("left", "right"), [("현원", "정원"), ("신청액", "지급액"), ("3월 신청액", "3월 지급액"), ("귀속월", "지급월")])
def test_columns_that_hold_different_things_are_not_joined_by_similar_name(tmp_path, left, right):
    rows = [["A1", 12], ["A2", 9], ["A3", 4]]
    first, second = _xlsx(tmp_path / "a.xlsx", [["사번", left], *rows]), _xlsx(tmp_path / "b.xlsx", [["사번", right], *rows])

    diff = WorkbookDiffEngine().compare_files(first, second)
    merged = ConsolidationEngine().consolidate_files([first, second]).result_frame

    assert left not in diff.before_to_after
    assert {left, right} <= set(merged.columns)
    assert merged[left].tolist()[:3] == [12, 9, 4] and merged[right].tolist()[3:] == [12, 9, 4]


@pytest.mark.parametrize("left, right", [
    ("작성자", "작성일자"), ("담당자", "담당업무"), ("담당자", "담당부서"), ("담당자", "담당자전화"), ("직책수당", "직무수당"), ("입사일자", "퇴사일자"),
    ("부서명", "부서코드"), ("부서", "부서장"), ("직급", "직급수당"), ("소득세", "지방소득세"), ("상반기점수", "하반기점수"), ("사업명", "사업비"),
    ("지급월", "생년월일"), ("employee name", "employee id"),
])
def test_values_do_not_move_into_a_column_with_a_similar_name(tmp_path, left, right):
    first = _xlsx(tmp_path / "a.xlsx", [["사번", left, "비고"], ["A1", "가", "x"], ["A2", "나", "y"]])
    second = _xlsx(tmp_path / "b.xlsx", [["사번", right, "비고"], ["B1", "다", "x"], ["B2", "라", "y"]])

    frame = ConsolidationEngine().consolidate_files([first, second]).result_frame

    assert {left, right} <= set(frame.columns)
    assert frame[right].tolist()[-2:] == ["다", "라"]


@pytest.mark.parametrize("left, right", [
    ("부서", "소속부서"), ("금액", "지급금액"), ("입사일", "최초입사일"), ("급여액", "급여총액"), ("주민번호", "주민등록번호"), ("기본급", "기본급여"),
    ("휴대전화번호", "휴대폰번호"), ("담당자", "업무담당자"), ("사번", "employee_id"), ("부서", "근무팀"), ("연장근로수당", "연장수당"), ("인원", "참석인원"),
])
def test_differently_written_names_of_one_column_are_still_joined(tmp_path, left, right):
    first = _xlsx(tmp_path / "a.xlsx", [["번", left, "비고"], ["1", "가", "x"], ["2", "나", "y"]])
    second = _xlsx(tmp_path / "b.xlsx", [["번", right, "비고"], ["3", "다", "x"], ["4", "라", "y"]])

    frame = ConsolidationEngine().consolidate_files([first, second]).result_frame

    assert right not in frame.columns
    assert frame[left].tolist() == ["가", "나", "다", "라"]


def test_monthly_table_keeps_a_column_already_named_like_the_new_ones():
    frame = pd.DataFrame({"열 기준": ["인사팀"], "값": ["가"], "1월": [10], "2월": [20]})

    long = HorizontalTableEngine().wide_to_long(frame, ["열 기준", "값"], ["1월", "2월"])

    assert long["열 기준"].tolist() == ["인사팀", "인사팀"]
    assert long["값"].tolist() == ["가", "가"]
    assert long.iloc[:, 2:].values.tolist() == [["1월", 10], ["2월", 20]]


def test_grade_and_position_are_joined_only_when_their_values_agree(tmp_path):
    grade = _xlsx(tmp_path / "a.xlsx", [["사번", "직급"], ["A1", "5급"], ["A2", "6급"], ["A3", "7급"]])
    position = _xlsx(tmp_path / "b.xlsx", [["사번", "직위"], ["A1", "팀장"], ["A2", "과장"], ["A3", "대리"]])
    same = _xlsx(tmp_path / "c.xlsx", [["사번", "직위"], ["A1", "5급"], ["A2", "6급"], ["A3", "7급"]])

    assert "직급" not in WorkbookDiffEngine().compare_files(grade, position).before_to_after
    assert WorkbookDiffEngine().compare_files(grade, same).before_to_after["직급"] == "직위"
    assert {"직급", "직위"} <= set(ConsolidationEngine().consolidate_files([grade, position]).result_frame.columns)


def test_broad_name_still_matches_a_narrow_one():
    pairs = ColumnMapper().map_columns(["이름", "지급액", "소속", "인원"], ["성명", "금액", "부서", "현원"]).target_to_source
    assert pairs == {"성명": "이름", "금액": "지급액", "부서": "소속", "현원": "인원"}


def test_subtotals_are_matched_by_department_written_after_the_label(tmp_path):
    def table(departments):
        rows = [["구분", "부서", "사번", "금액"]]
        for name in departments:
            rows += [["직원", name, f"{name}{number}", number] for number in range(1, 4)] + [["소계", name, None, 6 if name == "인사과" else 7]]
        return rows

    result = WorkbookDiffEngine().compare_files(
        _xlsx(tmp_path / "a.xlsx", table(["인사과", "총무과"])), _xlsx(tmp_path / "b.xlsx", table(["총무과", "인사과"])), key_columns=("사번",)
    )
    assert not _changed(result)


def test_removed_people_are_marked_even_when_many_rows_were_added(tmp_path, monkeypatch):
    monkeypatch.setattr("vhlookup_core.workbook_diff.LARGE_DIFF_MARK_CELL_LIMIT", 20)
    stay = [[f"K{number}", 1] for number in range(5)]
    before = _xlsx(tmp_path / "a.xlsx", [["사번", "금액"], ["퇴직자", 1], *stay])
    after = _xlsx(tmp_path / "b.xlsx", [["사번", "금액"], *stay, *[[f"N{number}", 1] for number in range(30)]])
    output = tmp_path / "결과.xlsx"
    WorkbookDiffReportWriter().write_xlsx(WorkbookDiffEngine().compare_files(before, after, key_columns=("사번",)), output)

    rows = {row[0].value: row[0] for row in load_workbook(output)["후파일_메모"].iter_rows()}
    assert rows["퇴직자"].font.strike and rows["퇴직자"].fill.patternType == "solid"
    assert rows["N29"].fill.patternType == "solid"


def test_different_months_are_mentioned_even_with_one_sheet_each(tmp_path):
    def book(name, sheet):
        path = tmp_path / name
        pd.DataFrame({"사번": ["A1", "A2"], "금액": [1, 2]}).to_excel(path, sheet_name=sheet, index=False)
        return path

    notice = lambda first, second: WorkbookDiffEngine().compare_files(book("a.xlsx", first), book("b.xlsx", second)).summary.get("sheet_notice")  # noqa: E731
    assert "'1월'" in notice("1월", "2월") and "'2월'" in notice("1월", "2월")
    assert not notice("Sheet1", "Sheet2") and not notice("급여", "급여대장") and not notice("1월", "1월")


def test_batch_check_goes_on_after_a_pair_that_cannot_be_compared(tmp_path):
    good = _xlsx(tmp_path / "정상.xlsx", [["사번", "금액"], ["A1", 1], ["A2", 2]])
    twice = _xlsx(tmp_path / "중복.xlsx", [["사번", "금액"], ["A1", 1], ["A1", 2]])
    notices = []
    outputs = write_batch_diffs([(twice, good), (good, good)], tmp_path / "결과", key_columns=("사번",), notices=notices)

    assert [path.name for path in outputs] == ["02_정상_대_정상_검증.xlsx"]
    assert len(notices) == 1 and "중복.xlsx / 정상.xlsx" in notices[0] and "2행, 3행" in notices[0]
    with pytest.raises(ValueError, match="중복.xlsx / 정상.xlsx"):
        write_batch_diffs([(twice, good)], tmp_path / "결과", key_columns=("사번",), notices=[])


@pytest.mark.parametrize(("how", "label", "value"), [("평균", "전체 평균", 200), ("최대", "전체 최대", 300), ("최소", "전체 최소", 100), ("합계", "합계", 600)])
def test_last_line_of_a_pivot_says_what_it_is(how, label, value):
    frame = pd.DataFrame({"부서": ["인사", "인사", "총무"], "월": ["1월", "2월", "1월"], "금액": [100, 200, 300]})
    plain = AdminWorkbookTools().build_pivot_summary(frame, "부서", None, "금액", how).pivot_frame
    crossed = AdminWorkbookTools().build_pivot_summary(frame, "부서", "월", "금액", how).pivot_frame

    assert plain.iloc[-1].tolist() == [label, value]
    assert crossed.columns[-1] == label and crossed.iloc[-1].tolist()[0] == label and crossed.iloc[-1].tolist()[-1] == value


def _submissions(tmp_path):
    rows = lambda name: [["부서", "성명", "신청액"], [name, "김가상", 100], [name, "이가상", 200], ["합계", None, 300]]
    return [_xlsx(tmp_path / f"{name}.xlsx", rows(name)) for name in ("가부", "나부")], rows


def test_merge_says_that_total_rows_came_along(tmp_path):
    files, rows = _submissions(tmp_path)
    plain = tmp_path / "다부.xlsx"
    pd.DataFrame(rows("다부")[:3]).to_excel(plain, sheet_name="합계", header=False, index=False)

    result = ConsolidationEngine().consolidate_files([*files, plain])

    found = [issue for issue in result.issues if issue.issue_type == "total_rows_included"]
    assert [(issue.file_name, issue.row_number, issue.details["result_indices"]) for issue in found] == [("가부.xlsx", 4, [2]), ("나부.xlsx", 4, [5])]
    assert len(result.result_frame) == 8  # 원본 줄은 지우지 않는다.
    assert any("합계 줄" in line for line in skipped_file_notices(result))

    book = tmp_path / "여러 시트.xlsx"
    with pd.ExcelWriter(book) as writer:
        for name in ("가부", "나부"):
            pd.DataFrame(rows(name)).to_excel(writer, sheet_name=name, header=False, index=False)
    merged = AdminWorkbookTools().write_merged_sheets_workbook(book, tmp_path / "합친.xlsx")
    review = pd.read_excel(tmp_path / "합친.xlsx", sheet_name="확인사항").set_index("시트명")["내용"]
    assert merged.total_row_count == 2 and "합계 줄 1개" in review["가부"]


def test_own_review_sheet_is_not_taken_as_data(tmp_path):
    tools = AdminWorkbookTools()
    source = _xlsx(tmp_path / "명단.xlsx", [["성명", "부서"], ["김가상", "인사"], ["이가상", "총무"]])
    tools.write_pivot_workbook(source, tmp_path / "피벗.xlsx", "부서")
    assert tools.load_table(tmp_path / "피벗.xlsx")[1]["sheet_name"] == "피벗요약"
    assert tools.list_sheet_names(tmp_path / "피벗.xlsx") == ("피벗요약",)

    PrivacyMaskingEngine().write_xlsx(source, tmp_path / "가림.xlsx")
    assert load_table(tmp_path / "가림.xlsx")["부서"].tolist() == ["인사", "총무"]

    for number in range(4):  # 결과를 다시 정리해도 같은 사람이 남는다.
        result = tools.clean_file(source)
        assert result.result_frame["성명"].tolist() == ["김가상", "이가상"]
        source = ReportWriter().write_xlsx(result, tmp_path / f"정리{number}.xlsx")

    with pd.ExcelWriter(tmp_path / "직접 만든 것.xlsx") as writer:
        pd.DataFrame([["사번", "할 일"], ["0001", "서명"]]).to_excel(writer, sheet_name="확인사항", header=False, index=False)
    assert tools.load_table(tmp_path / "직접 만든 것.xlsx")[1]["sheet_name"] == "확인사항"


def test_pivot_says_which_amounts_were_left_out(tmp_path):
    source = _xlsx(tmp_path / "지급.xlsx", [["순위", "부서", "지급액"], [1, "인사", 1000], [2, "인사", "(100)"], [2, "총무", "미정"]])
    tools = AdminWorkbookTools()

    result = tools.write_pivot_workbook(source, tmp_path / "피벗.xlsx", "순위", None, "지급액", "합계")

    review = pd.read_excel(tmp_path / "피벗.xlsx", sheet_name="확인사항")
    left_out = review[review["구분"] == "숫자 오류"]["내용"].tolist()
    assert review["구분"].tolist()[:2] == ["숫자 오류", "숫자 오류"]
    assert "'(100)'" in left_out[0] and "음수면" in left_out[0] and "음수면" not in left_out[1]
    assert "2행" in " ".join(pivot_notices(result))


def _people(count=30):
    return [(f"{number:04d}", f"김가{'나다라마바사아자차카'[number % 10]}{number}", 3_000_000 - number * 7_000) for number in range(1, count + 1)]


@pytest.mark.parametrize("title", ["연번", "순 번", "번호", "No.", "일련번호", "순위", "구분", None])
def test_numbers_given_to_rows_are_not_used_to_match_people(tmp_path, title):
    people = _people()
    names = _xlsx(tmp_path / "명단.xlsx", [[title, "사번", "성명"], *([row, person[0], person[1]] for row, person in enumerate(people, 1))])
    pay = _xlsx(tmp_path / "급여.xlsx", [[title, "사번", "급여"], *([row, person[0], person[2]] for row, person in enumerate(reversed(people), 1))])
    shorter = _xlsx(tmp_path / "명단2.xlsx", [[title, "사번", "성명"], *([row, person[0], person[1]] for row, person in enumerate(people[1:], 1))])

    merged = ConsolidationEngine().merge_files_by_columns([names, pay]).result_frame
    compared = WorkbookDiffEngine().compare_files(names, shorter)

    assert dict(zip(merged["사번"], merged["급여"])) == {number: amount for number, _name, amount in people}
    assert compared.key_columns == ("사번",)
    assert compared.diff_frame.loc[compared.diff_frame["상태"] == "값 다름", "컬럼명"].isin(["사번", "성명"]).sum() == 0


def test_row_numbers_alone_do_not_pair_two_lists(tmp_path):
    left = _xlsx(tmp_path / "명단.xlsx", [["연번", "성명"], [1, "김가상"], [2, "이가상"], [3, "박가상"]])
    right = _xlsx(tmp_path / "급여.xlsx", [["연번", "급여"], [1, 300], [2, 100], [3, 200]])

    with pytest.raises(ValueError, match="새로 매기는 번호"):
        ConsolidationEngine().merge_files_by_columns([left, right])
    chosen = {str(right.resolve()): {"source_key_columns": ("연번",), "base_key_columns": ("연번",), "value_columns": ("급여",)}}
    merged = ConsolidationEngine().merge_files_by_columns([left, right], merge_plans_by_file=chosen).result_frame
    assert merged["급여"].astype(int).tolist() == [300, 100, 200]  # 직접 고르면 그대로 쓴다.

    kept = _xlsx(tmp_path / "명단2.xlsx", [["연번", "성명"], [1, "김가상"], [3, "박가상"]])
    assert WorkbookDiffEngine().compare_files(left, kept).key_columns  # 지운 뒤 번호를 그대로 두었으면 그 번호로 맞춘다.
    monthly = [_xlsx(tmp_path / f"{name}.xlsx", [["월", "부서", name], *([month, "총무과", month * 10] for month in range(1, 13))]) for name in ("인원", "예산")]
    merged = ConsolidationEngine().merge_files_by_columns(monthly).result_frame
    assert merged["예산"].astype(int).tolist() == [month * 10 for month in range(1, 13)]


def test_cleaned_files_are_merged_and_compared_by_person(tmp_path):
    people = _people(12)
    parts = {"가부": people[:5], "나부": people[5:], "전": people, "후": people[1:]}
    cleaned = {}
    for name, rows in parts.items():
        source = _xlsx(tmp_path / f"{name}.xlsx", [["사번", "성명", "급여"], *map(list, rows)])
        cleaned[name] = ReportWriter().write_xlsx(AdminWorkbookTools().clean_file(source), tmp_path / f"정리_{name}.xlsx")

    result = ConsolidationEngine().consolidate_files([cleaned["가부"], cleaned["나부"]])
    assert result.summary["successful_file_count"] == 2
    assert result.result_frame["사번"].tolist() == [person[0] for person in people]
    assert result.result_frame["원본 파일명"].tolist() == ["가부.xlsx"] * 5 + ["나부.xlsx"] * 7

    compared = WorkbookDiffEngine().compare_files(cleaned["전"], cleaned["후"])
    assert compared.key_columns == ("사번",)
    assert _changed(compared) == set()


def test_changed_phone_number_is_a_change_not_another_person(tmp_path):
    rows = [["성명", "전화번호", "사번"], *([name, f"010-1234-{number}", number] for number, name, _pay in _people(8))]
    later = [list(row) for row in rows]
    later[3][1] = "010-9999-0000"

    result = WorkbookDiffEngine().compare_files(_xlsx(tmp_path / "b.xlsx", rows), _xlsx(tmp_path / "a.xlsx", later))

    assert _changed(result) == {("0003", "전화번호")}


def _table(rows):
    detector = HeaderDetector()
    sheet = SheetData(name="s", frame=pd.DataFrame(rows, dtype=object))
    detection = detector.detect(sheet)
    return detection, detector.apply(sheet, detection)


@pytest.mark.parametrize(
    "above",
    [[], [["2026년 명단", None, None, None], [None] * 4], [["담당: 총무과", None, None, "작성일: 2026-12-24"]], [["총무과", None, None, "단위: 원"]]],
)
def test_first_people_are_not_lost_when_titles_are_unfamiliar(above):
    # '교번', '수당', '비고'는 제목 낱말 목록에 없고 한 칸은 비어 있다.
    titles = ["교번", None, "수당", "비고"]
    people = [["A-052", 1, 0, "확인"], ["A-275", 2, 50000, "파견"], ["A-300", 3, None, None], ["A-301", 4, 120000, "휴직"]]

    _detection, table = _table([*above, titles, *people])

    assert table["교번"].tolist() == ["A-052", "A-275", "A-300", "A-301"]
    assert list(table.columns)[2:] == ["수당", "비고"]


def test_first_people_are_not_lost_when_early_rows_are_sparse():
    rows = [["과정", "강사", "기본급"], ["안전 교육", None, None], ["직무 교육", None, None], ["리더십", None, None]]
    rows += [["안전 교육", None, None], ["직무 교육", "박가상", 2_820_000], ["리더십", "이가상", 3_580_000], ["안전 교육", "김가상", 4_430_000]]

    _detection, table = _table(rows)

    assert len(table) == 7
    assert list(table.columns) == ["과정", "강사", "기본급"]


def test_table_without_titles_loses_only_its_first_row_and_says_so():
    detection, table = _table([["할 일", None], [1, "원고 확인"], [2, "월별 일정 정리"], [3, "13:20 안내문 고치기"], [4, "명단 받기"]])

    assert table.iloc[:, 1].tolist() == ["월별 일정 정리", "13:20 안내문 고치기", "명단 받기"]
    assert any("제목 줄이 보이지 않아" in warning for warning in detection.warnings)


def _pay_inquiry(rows):
    """급여 조회 화면을 내려받은 파일의 모양. 사번 쪽 제목은 첫 줄, 항목 이름은 셋째 줄에 있고 그 아래 TOTAL 줄이 온다."""
    totals = [sum(row[position] for row in rows) for position in range(3, 8)]
    return [
        ["기간별급상여내역조회", *[None] * 7],
        ["사원", "교직원번호", "적용연월", "KRW", "KRW", "KRW", "KRW", "집계"],
        [None, None, None, "지급", "지급", "공제", "합산", "합계"],
        ["A", "D", "V", "기본연봉월액", "정액급식비", "소득세", "실지급액", "실지급액"],
        ["TOTAL", None, None, *totals],
        *rows,
    ]


def test_three_line_titles_of_a_pay_inquiry_are_read_together(tmp_path):
    rows = [["김가상", "R001", "2026-12", 3_000_000, 140_000, 90_000, 3_050_000, 3_050_000], ["이가상", "R002", "2026-12", 4_000_000, 140_000, 150_000, 3_990_000, 3_990_000]]
    detection, table = _table(_pay_inquiry(rows))

    assert (detection.header_row_number, detection.header_row_count) == (2, 3)
    assert list(table.columns) == ["사원", "교직원번호", "적용연월", "기본연봉월액", "정액급식비", "소득세", "합산_실지급액", "합계_실지급액"]
    assert total_row_mask(table).tolist() == [True, False, False]

    later = [rows[1][:], rows[0][:]]
    later[0][5] = 160_000
    result = WorkbookDiffEngine().compare_files(_xlsx(tmp_path / "11월.xlsx", _pay_inquiry(rows)), _xlsx(tmp_path / "12월.xlsx", _pay_inquiry(later)))
    assert result.key_columns == ("교직원번호",)
    assert _changed(result) == {("R002", "소득세"), ("TOTAL", "소득세")}


def test_two_line_titles_with_many_plain_columns_are_read_together():
    rows = [["연번", "교번", "성명", "직종", "경영평가 성과급", None, None, "비고"], [None, None, None, None, "기준월봉", "등급", "지급률", None]]
    rows += [[1, "A-052", "김가상", "일반직", 3_000_000, "S", 2.5, None], [2, "A-275", "이가상", "연구직", 3_100_000, "A", 2.0, "파견"], [3, "A-300", "박가상", "일반직", 2_900_000, "B", 1.5, None]]

    detection, table = _table(rows)

    assert detection.header_row_count == 2
    assert list(table.columns) == ["연번", "교번", "성명", "직종", "경영평가 성과급_기준월봉", "경영평가 성과급_등급", "경영평가 성과급_지급률", "비고"]
    assert table["교번"].tolist() == ["A-052", "A-275", "A-300"]


@pytest.mark.parametrize("title", ["기안(접수)자", "챙길 사람", "1차 평정자", "평가자_1차", "연구책임자", "지도교수", "소속장", "상담원2", "author"])
def test_columns_of_names_are_found_by_title_ending_and_values(title):
    frame = pd.DataFrame({title: ["김가상", "이가상 과장", None, "박가상(총무과)"], "문서명": ["a", "b", "c", "d"]})

    assert PrivacyMaskingEngine().detect_maskable_columns(frame) == {title: ["이름"]}


@pytest.mark.parametrize(
    ("title", "values"),
    [
        ("계약형태", ["정규직", "무기직", "기간제", "전문직"]),
        ("구분", ["정규직", "공무직", "연구직", "전문직"]),
        ("근무 현장", ["강남점", "성수동", "문정동", "이천점"]),
        ("기관", ["조달청", "국세청", "기상청", "병무청"]),
        ("결재일자", ["2026-12-01", "2026-12-02", "2026-12-03", "2026-12-04"]),
        ("점검 확인", ["이상무", "이상무", "이상무", "이상무"]),
        ("지원 인원", [3, 4, 5, 6]),
    ],
)
def test_columns_that_only_look_like_names_are_not_masked(title, values):
    assert PrivacyMaskingEngine().detect_maskable_columns(pd.DataFrame({title: values})) == {}


def test_birthdate_in_a_title_is_masked_but_a_date_title_is_not():
    frame = pd.DataFrame({"생년월일: 1990-01-01": ["확인"], "홍가상 900101생": ["확인"], "2026-12-01": ["출근"]})

    result = PrivacyMaskingEngine().mask_frame(frame)

    assert list(result.masked_frame.columns) == ["생년월일: **********", "홍가상 ******생", "2026-12-01"]
    assert "1990" not in result.records.to_csv() + str(result.summary)


@pytest.mark.parametrize("titled", [True, False])
def test_masking_a_list_without_titles_says_names_may_remain(tmp_path, titled):
    people = [["김가상", "1990-01-01", "총무과"], ["이가상", "1988-03-04", "인사과"], ["박가상", "1979-10-20", "재무과"], ["최가상", "1991-05-06", "총무과"]]
    notices: list[str] = []

    PrivacyMaskingEngine().write_xlsx(_xlsx(tmp_path / "명단.xlsx", ([["성명", "생년월일", "부서"]] if titled else []) + people), tmp_path / "결과.xlsx", notices=notices)

    assert any("제목" in notice for notice in notices) is not titled
