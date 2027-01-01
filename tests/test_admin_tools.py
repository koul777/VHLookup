import re
from zipfile import ZipFile

import pandas as pd
import pytest
from openpyxl import load_workbook

from vhlookup_core.admin_tools import AdminWorkbookTools
from vhlookup_core.models import SheetData, WorkbookSource
from vhlookup_core.report import ReportWriter


def test_admin_clean_file_preserves_columns_and_adds_review_metadata(tmp_path):
    source = tmp_path / "dirty.xlsx"
    pd.DataFrame(
        [
            ["보고서", None, None, None],
            ["Employee_Name", "Department", "Salary", "Memo"],
            [" 홍길동 ", "IT", 100, " 확인 "],
            [None, None, None, None],
            ["김영희", "Sales", 200, None],
        ]
    ).to_excel(source, header=False, index=False)

    result = AdminWorkbookTools().clean_file(source)

    assert list(result.result_frame.columns) == [
        "원본 파일명",
        "원본 시트명",
        "원본 행 번호",
        "Employee_Name",
        "Department",
        "Salary",
        "Memo",
    ]
    assert len(result.result_frame) == 2
    assert result.result_frame.loc[0, "Employee_Name"] == "홍길동"
    assert result.result_frame.loc[0, "Memo"] == "확인"
    assert result.summary["row_count"] == 2


def test_admin_split_workbook_infers_department_column(tmp_path):
    source = tmp_path / "hr.xlsx"
    output = tmp_path / "split.xlsx"
    pd.DataFrame(
        {
            "Employee_Name": ["A", "B", "C"],
            "Department": ["IT", "Sales", "IT"],
            "Salary": [100, 200, 300],
        }
    ).to_excel(source, index=False)

    tools = AdminWorkbookTools()
    frame, _metadata = tools.load_table(source)
    assert tools.infer_split_column(frame) == "Department"

    split_result = tools.write_split_workbook(source, output)
    sheets = pd.read_excel(output, sheet_name=None)
    workbook = load_workbook(output)
    first_sheet = workbook[workbook.sheetnames[0]]

    assert split_result.split_column == "Department"
    assert {"확인사항", "전체", "IT", "Sales"} <= set(sheets)
    assert workbook.sheetnames[0] == "IT"
    assert first_sheet["B1"].comment is None
    assert first_sheet["B2"].comment is None
    assert len(sheets["IT"]) == 2


def test_split_and_pivot_priorities_preserve_ties_cardinality_and_numeric_threshold():
    frame = pd.DataFrame({
        "부서": [f"부서{i}" for i in range(40)],
        "부서A": [" a ", "a", "b", None] * 10,
        "부서B": [" a", "b ", "b", " "] * 10,
        "월": ["1월", "2월"] * 20,
        "금액": [1, 2, "오류", "오류"] * 10,
        "예산A": ["1,000원", "2", "3", None] * 10,
        "예산B": [1, 2, 3, "오류"] * 10,
    })
    original = frame.copy()
    tools = AdminWorkbookTools()
    assert tools.infer_split_column(frame) == "부서B"
    assert tools.infer_pivot_defaults(frame) == {
        "row_column": "부서B", "column_column": "월", "value_column": "예산A", "aggregation": "합계"
    }
    assert tools.infer_pivot_defaults(frame.drop(columns="예산A"))["value_column"] == "예산B"
    pd.testing.assert_frame_equal(frame, original)


def test_sheet_selection_uses_metadata_and_requests_only_selected_tables(tmp_path):
    calls = []
    source = tmp_path / "monthly.xlsx"

    class Loader:
        def sheet_names(self, path):
            return (" 1월 ", "2월", "3월")

        def load(self, path, max_rows=None, sheet_names=None):
            calls.append((max_rows, sheet_names))
            sheets = tuple(
                SheetData(name, pd.DataFrame([["부서", "금액"], [" 총무 ", 100]]))
                for name in self.sheet_names(path) if name in sheet_names
            )
            return WorkbookSource(path, sheets)

    tools = AdminWorkbookTools(loader=Loader())
    assert tools.list_sheet_names(source) == (" 1월 ", "2월", "3월")
    with pytest.raises(ValueError, match="하나 이상"):
        tools.prepare_merged_sheets(source, sheet_names=[])
    assert not calls
    frame, metadata = tools.prepare_pivot_source(source, max_rows=250, sheet_names=["3월", " 1월 ", "3월"])
    assert calls == [(250, ("3월", " 1월 "))]
    assert metadata["requested_sheet_names"] == ("3월", " 1월 ")
    assert metadata["sheet_names"] == (" 1월 ", "3월")
    assert frame["원본 시트명"].tolist() == ["1월", "3월"]
    assert frame["부서"].tolist() == ["총무", "총무"]
    with pytest.raises(KeyError, match="4월"):
        tools.prepare_merged_sheets(source, sheet_names=["3월", "4월"])


def test_sheet_merge_stacks_selected_sheets_and_keeps_source_name(tmp_path):
    source = tmp_path / "monthly.xlsx"
    output = tmp_path / "merged.xlsx"
    with pd.ExcelWriter(source, engine="openpyxl") as writer:
        pd.DataFrame(
            {
                "부서": ["총무", "예산"],
                "월": ["1월", "1월"],
                "금액": [100, 200],
            }
        ).to_excel(writer, sheet_name="1월", index=False)
        pd.DataFrame(
            {
                "부서": ["총무"],
                "월": ["2월"],
                "금액": [150],
                "메모": ["추가 컬럼"],
            }
        ).to_excel(writer, sheet_name="2월", index=False)
        pd.DataFrame().to_excel(writer, sheet_name="빈시트", index=False)

    tools = AdminWorkbookTools()
    merged, metadata = tools.prepare_merged_sheets(source)

    assert list(tools.list_sheet_names(source)) == ["1월", "2월", "빈시트"]
    assert len(merged) == 3
    assert list(merged["원본 시트명"]) == ["1월", "1월", "2월"]
    assert merged.loc[2, "메모"] == "추가 컬럼"
    assert pd.isna(merged.loc[0, "메모"])
    assert metadata["sheet_names"] == ("1월", "2월")
    assert metadata["skipped_sheet_names"] == ("빈시트",)

    result = tools.write_merged_sheets_workbook(source, output)
    sheets = pd.read_excel(output, sheet_name=None)

    assert result.sheet_names == ("1월", "2월")
    assert result.skipped_sheet_names == ("빈시트",)
    assert result.row_count == 3
    assert list(sheets) == ["합친결과", "확인사항"]
    assert "시트별 처리" in set(sheets["확인사항"]["구분"])


def test_pivot_uses_all_selected_sheets_instead_of_only_first(tmp_path):
    source = tmp_path / "monthly_budget.xlsx"
    output = tmp_path / "pivot_all_sheets.xlsx"
    with pd.ExcelWriter(source, engine="openpyxl") as writer:
        pd.DataFrame({"부서": ["총무", "예산"], "월": ["1월", "1월"], "금액": [100, 200]}).to_excel(
            writer, sheet_name="1월", index=False
        )
        pd.DataFrame({"부서": ["총무", "예산"], "월": ["2월", "2월"], "금액": [150, 50]}).to_excel(
            writer, sheet_name="2월", index=False
        )

    tools = AdminWorkbookTools()
    frame, metadata = tools.prepare_pivot_source(source)
    summary = tools.build_pivot_summary(
        frame,
        row_column="부서",
        column_column="월",
        value_column="금액",
        aggregation="합계",
        metadata=metadata,
    )
    totals = summary.pivot_frame.set_index("부서")

    assert len(frame) == 4
    assert metadata["sheet_names"] == ("1월", "2월")
    assert totals.loc["총무", "합계"] == 250
    assert totals.loc["합계", "합계"] == 500

    result = tools.write_pivot_workbook(
        source,
        output,
        row_column="부서",
        column_column="월",
        value_column="금액",
        aggregation="합계",
    )
    pivot = pd.read_excel(output, sheet_name="피벗요약").set_index("부서")
    selected_frame, selected_metadata = tools.prepare_pivot_source(source, sheet_names=["2월"])

    assert result.row_count == 4
    assert pivot.loc["합계", "합계"] == 500
    assert len(selected_frame) == 2
    assert selected_metadata["sheet_names"] == ("2월",)


def test_clean_file_report_can_be_written(tmp_path):
    source = tmp_path / "dirty.xlsx"
    output = tmp_path / "cleaned.xlsx"
    pd.DataFrame({"성명": ["홍길동"], "부서": ["총무"]}).to_excel(source, index=False)

    result = AdminWorkbookTools().clean_file(source)
    ReportWriter().write_xlsx(result, output)
    sheets = pd.read_excel(output, sheet_name=None)

    assert set(sheets) == {"결과", "확인사항"}
    assert "파일 정리" in set(sheets["확인사항"]["구분"])


def test_pivot_summary_builds_cross_tab_and_workbook(tmp_path):
    source = tmp_path / "budget.xlsx"
    output = tmp_path / "pivot.xlsx"
    pd.DataFrame(
        {
            "부서": ["총무", "총무", "예산", "예산"],
            "월": ["1월", "2월", "1월", "2월"],
            "사업명": ["교육", "교육", "홍보", "홍보"],
            "금액": [100, 150, 200, 50],
        }
    ).to_excel(source, index=False)

    tools = AdminWorkbookTools()
    frame, _metadata = tools.prepare_pivot_source(source)
    defaults = tools.infer_pivot_defaults(frame)
    assert defaults["row_column"] == "부서"
    assert defaults["value_column"] == "금액"

    summary = tools.build_pivot_summary(frame, row_column="부서", column_column="월", value_column="금액", aggregation="합계")
    totals = summary.pivot_frame.set_index("부서")

    assert totals.loc["총무", "1월"] == 100
    assert totals.loc["총무", "2월"] == 150
    assert totals.loc["총무", "합계"] == 250
    assert totals.loc["합계", "합계"] == 500

    result = tools.write_pivot_workbook(source, output, row_column="부서", column_column="월", value_column="금액", aggregation="합계")
    sheets = pd.read_excel(output, sheet_name=None)
    workbook = load_workbook(output)

    assert result.row_column == "부서"
    assert set(sheets) == {"피벗요약", "확인사항"}
    assert workbook.sheetnames[0] == "피벗요약"
    assert "상위 목록" in set(sheets["확인사항"]["구분"])
    assert workbook["피벗요약"]["A1"].comment is not None
    with ZipFile(output) as archive:
        drawing_xml = "\n".join(
            archive.read(name).decode("utf-8", errors="ignore")
            for name in archive.namelist()
            if "commentsDrawing" in name
        )
    assert "width:420px" in drawing_xml
    heights = [int(value) for value in re.findall(r"height:(\d+)px", drawing_xml)]
    assert heights
    assert min(heights) >= 160
    assert sheets["피벗요약"].set_index("부서").loc["예산", "합계"] == 250


def test_pivot_summary_count_and_invalid_numeric_rows(tmp_path):
    frame = pd.DataFrame(
        {
            "기관명": ["A기관", "A기관", "B기관"],
            "상태": ["제출", "미제출", "제출"],
            "금액": ["1,000원", "오류", "50"],
        }
    )
    tools = AdminWorkbookTools()

    count_summary = tools.build_pivot_summary(frame, row_column="기관명", column_column="상태", aggregation="건수")
    count_totals = count_summary.pivot_frame.set_index("기관명")
    assert count_totals.loc["A기관", "합계"] == 2
    assert count_totals.loc["합계", "합계"] == 3

    sum_summary = tools.build_pivot_summary(frame, row_column="기관명", value_column="금액", aggregation="합계")
    sum_totals = sum_summary.pivot_frame.set_index("기관명")
    assert sum_totals.loc["A기관", "금액_합계"] == 1000
    assert sum_totals.loc["B기관", "금액_합계"] == 50
    assert len(sum_summary.invalid_rows) == 1
    assert sum_summary.invalid_rows.iloc[0]["기관명"] == "A기관"
    assert sum_summary.invalid_rows.iloc[0]["상태"] == "미제출"


def test_pivot_average_numbers_are_rounded_and_formatted(tmp_path):
    source = tmp_path / "scores.xlsx"
    output = tmp_path / "pivot_average.xlsx"
    pd.DataFrame(
        {
            "부서": ["총무", "총무", "예산"],
            "월": ["1월", "2월", "1월"],
            "점수": [100, 101, 10 / 3],
        }
    ).to_excel(source, index=False)

    tools = AdminWorkbookTools()
    frame, _metadata = tools.prepare_pivot_source(source)
    summary = tools.build_pivot_summary(frame, row_column="부서", value_column="점수", aggregation="평균")

    averages = summary.pivot_frame.set_index("부서")
    assert averages.loc["총무", "점수_평균"] == 100.5
    assert averages.loc["예산", "점수_평균"] == 3.33

    tools.write_pivot_workbook(source, output, row_column="부서", value_column="점수", aggregation="평균")
    workbook = load_workbook(output)
    sheet = workbook["피벗요약"]

    assert sheet["B2"].value == 100.5
    assert sheet["B2"].number_format == "#,##0.##"
    assert sheet["B3"].value == 3.33
