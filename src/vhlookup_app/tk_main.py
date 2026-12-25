from __future__ import annotations

import os
import queue
import sys
import threading
import traceback
from collections.abc import Sequence
from numbers import Integral, Real
from datetime import datetime
from pathlib import Path
from tkinter import BooleanVar, Canvas, END, Listbox, StringVar, Text, Tk, Toplevel, filedialog, messagebox, simpledialog
from tkinter import ttk

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from vhlookup_core import (
    AutoLookupPlanner,
    AdminWorkbookTools,
    APP_DISPLAY_NAME,
    ConsolidationEngine,
    ExcelLoader,
    HeaderDetector,
    KeySpec,
    OrganizationOrderSorter,
    PivotWorkbookResult,
    PrivacyMaskingEngine,
    ReportWriter,
    SheetDetector,
    WorkbookDiffEngine,
    WorkbookDiffReportWriter,
    get_template,
    template_catalog_frame,
    template_usage_frame,
)
from vhlookup_core.excel_output import is_source_file
from vhlookup_core.horizontal import HorizontalTableEngine
from vhlookup_core.merge import MergeEngine
from vhlookup_core.keys import review_key_pair
from vhlookup_core.loader import file_labels
from vhlookup_core.mapper import value_kind
from vhlookup_core.models import JobResult
from vhlookup_core.reconciliation import ReconciliationEngine
from vhlookup_core.settings import SettingsStore
from vhlookup_core.sheet import left_out_message
from vhlookup_core.workbook_diff import write_batch_diffs


APP_TITLE = APP_DISPLAY_NAME
PREVIEW_LOAD_ROW_LIMIT = 250
WIDTH_SCAN_ROW_LIMIT = 200


def shows_thousands(column: object, number: float) -> bool:
    """미리보기에서 천 단위 쉼표를 찍을 열인지. 사번 20230015나 연도 2026에 쉼표를 찍으면 다른 값으로 보인다."""
    name, kind = str(column).strip(), value_kind(column)
    if kind in {"금액", "인원", "건수", "일수", "점수"} or name[:1].isdigit():  # "1월" 열에는 금액이 든다.
        return True
    return kind is None and abs(number) >= 10_000 and not name.endswith("번")


class JobCancelled(Exception):
    """Raised at a progress checkpoint when the user stops a running job."""


def app_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[2]


def resource_path(relative_path: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", app_base_dir()))
    return base / relative_path


def load_table(path: Path, max_rows: int | None = None, notices: list[str] | None = None):
    """파일의 표 하나를 읽는다. notices를 주면 넣지 않은 시트가 있을 때 알리는 말을 더한다."""
    loader = ExcelLoader()
    header_detector = HeaderDetector()
    sheet_detector = SheetDetector(header_detector)
    source = loader.load(path, max_rows=max_rows)
    sheet = sheet_detector.select(source)
    if notices is not None and sheet.left_out_sheets:
        notices.append(left_out_message(sheet, Path(path).name))
    detection = header_detector.detect(sheet)
    return header_detector.apply(sheet, detection)


def error_text(exc: Exception) -> str:
    """오류 창에 보일 말. 다른 프로그램이 잡고 있는 파일이면 할 일을 알려 준다."""
    if isinstance(exc, PermissionError):
        name = f"파일을 읽거나 저장하지 못했습니다: {Path(exc.filename).name}. " if exc.filename else "파일을 읽거나 저장하지 못했습니다. "
        return name + "엑셀에서 열려 있으면 닫고, 읽기 전용이면 다른 이름으로 저장하세요."
    # KeyError는 str()로 바꾸면 문장이 따옴표에 싸인다.
    return str(exc.args[0]) if isinstance(exc, KeyError) and exc.args else str(exc)


def skipped_file_notices(result: JobResult) -> list[str]:
    """합친 결과에 들어가지 않은 파일과 시트를 알리는 말. 없으면 빈 목록."""
    lines: list[str] = []
    for issue_type, title in (
        ("file_processing_failed", f"파일 {result.summary.get('file_count', 0)}개 가운데 {{count}}개가 결과에서 빠졌습니다."),
        ("sheet_left_out", "파일 {count}개는 시트 하나만 넣었습니다."),
        ("total_rows_included", "파일 {count}개에 있던 합계 줄이 함께 들어갔습니다."),
    ):
        found = [issue for issue in result.issues if issue.issue_type == issue_type]
        if not found:
            continue
        lines.append(title.format(count=len(found)))
        lines += [f"- {issue.file_name}: {issue.message}" for issue in found[:5]]
        if len(found) > 5:
            lines.append(f"- 그 밖에 {len(found) - 5}개는 결과 파일의 확인사항 시트에 있습니다.")
    counts: dict[str, int] = {}
    for issue in result.issues:
        if issue.issue_type == "shared_value_differs":
            column = issue.details["result_columns"][0]
            counts[column] = counts.get(column, 0) + issue.details["difference_count"]
    if counts:
        listed = ", ".join(f"'{column}' {count}행" for column, count in counts.items())
        lines.append(f"두 파일에 함께 있는 열인데 값이 서로 다른 행이 있습니다: {listed}. 어느 값이 맞는지 확인사항 시트를 보고 정하세요.")
    twins = sum(issue.issue_type == "key_separator_differs" for issue in result.issues)
    if twins:
        lines.append(f"공백이나 하이픈, 대소문자만 달라 짝을 짓지 못한 기준값이 {twins}개 있습니다. 확인사항 시트에 두 파일의 행 번호가 있습니다.")
    for issue_type, reason in (("same_name_unclear", "이름이 같은 사람이 여럿이라"), ("leading_zero_unclear", "앞자리 0만 다른 기준값이 여럿이라")):
        count = sum(issue.issue_type == issue_type for issue in result.issues)
        if count:
            lines.append(f"{reason} 값을 붙이지 않은 행이 {count}개 있습니다. 확인사항 시트를 보고 직접 옮기거나 원본을 고친 뒤 다시 합치세요.")
    return lines


def pivot_notices(result: PivotWorkbookResult) -> list[str]:
    """피벗 계산에서 뺀 행을 알리는 말. 없으면 빈 목록."""
    lines: list[str] = []
    if result.total_row_count:
        lines.append(
            f"원본에 있던 합계 행 {result.total_row_count}개는 두 번 더해지지 않게 빼고 계산했습니다. "
            "확인사항 시트에서 원본의 합계와 맞는지 확인하세요."
        )
    if result.invalid_value_count:
        lines.append(
            f"숫자로 읽지 못한 {result.invalid_value_count}행은 빼고 계산했습니다. "
            "확인사항 시트에 적힌 값을 원본에서 고친 뒤 다시 만드세요."
        )
    return lines


def attach_auto_summary(result: JobResult, plan, workflow: str) -> JobResult:
    result.mapping_records.extend(plan.evidence_rows)
    result.summary["workflow"] = workflow
    result.summary["auto_key_columns"] = " + ".join(plan.key_spec.reference_key_columns)
    result.summary["auto_target_key_columns"] = " + ".join(plan.key_spec.target_columns())
    if plan.value_columns:
        result.summary["auto_value_columns"] = ", ".join(plan.value_columns)
    return result


def style_workbook(workbook) -> None:
    header_fill = PatternFill("solid", fgColor="1F6F5F")
    header_font = Font(color="FFFFFF", bold=True)
    for sheet in workbook.worksheets:
        sheet.freeze_panes = "A2"
        if sheet.max_row > 1 and sheet.max_column > 0:
            sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for column_cells in sheet.iter_cols(max_row=min(sheet.max_row, WIDTH_SCAN_ROW_LIMIT + 1)):
            max_length = 0
            column_letter = get_column_letter(column_cells[0].column)
            for cell in column_cells:
                value = "" if cell.value is None else str(cell.value)
                max_length = max(max_length, min(len(value), 48))
            sheet.column_dimensions[column_letter].width = max(10, min(max_length + 2, 50))


DEMO_TOUR_ROWS = [
    {
        "순서": "01",
        "결과 파일": "01_개인정보_마스킹결과.xlsx",
        "업무 상황": "개인정보 마스킹",
        "열어볼 시트": "마스킹결과, 마스킹내역",
        "확인 포인트": "이름, 고유식별번호, 연락처, 이메일, 계좌번호, 주소, 생년월일 마스킹",
    },
    {
        "순서": "02",
        "결과 파일": "02_분류별_시트나누기.xlsx",
        "업무 상황": "분류별 시트 나누기",
        "열어볼 시트": "분류별 시트, 전체, 확인사항",
        "확인 포인트": "부서별 시트 자동 생성과 전체 원본 시트 보존",
    },
    {
        "순서": "03",
        "결과 파일": "03_제출자료_수합결과.xlsx",
        "업무 상황": "엑셀/CSV 파일 여러 개 합치기",
        "열어볼 시트": "결과, 자동추천근거, 확인필요, 개인정보점검",
        "확인 포인트": "제목 행과 안내문을 건너뛰고 컬럼명을 자동으로 맞춘 통합본",
    },
    {
        "순서": "04",
        "결과 파일": "04_전후파일_검증결과.xlsx",
        "업무 상황": "전/후 파일 검증",
        "열어볼 시트": "후파일_메모, 확인사항",
        "확인 포인트": "값 변경, 추가 행, 누락 행을 색과 메모로 확인",
    },
    {
        "순서": "05",
        "결과 파일": "05_월별표_목록형변환.xlsx",
        "업무 상황": "월별표 목록형 변환",
        "열어볼 시트": "결과",
        "확인 포인트": "월별 컬럼을 열 기준/값 형태의 목록형 자료로 변환",
    },
    {
        "순서": "06",
        "결과 파일": "06_피벗요약표_결과.xlsx",
        "업무 상황": "피벗 요약표 만들기",
        "열어볼 시트": "피벗요약, 확인사항",
        "확인 포인트": "부서별/월별 예산 집행 합계 요약",
    },
]


DEMO_SECURITY_ROWS = [
    {"항목": "AI 사용", "내용": "사용 안 함"},
    {"항목": "외부 API", "내용": "호출 안 함"},
    {"항목": "클라우드 업로드", "내용": "없음"},
    {"항목": "원본 파일", "내용": "수정하지 않음"},
    {"항목": "결과 저장", "내용": "사용자 PC의 로컬 폴더에 새 xlsx 파일로 저장"},
    {"항목": "검토 방식", "내용": "먼저확인, 확인필요, 자동추천근거, 개인정보점검 시트로 사람이 확인 가능"},
]


def write_demo_tour(output_dir: Path) -> None:
    path = output_dir / "00_샘플_둘러보기.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        pd.DataFrame(DEMO_TOUR_ROWS).to_excel(writer, sheet_name="샘플순서", index=False)
        pd.DataFrame(DEMO_SECURITY_ROWS).to_excel(writer, sheet_name="보안원칙", index=False)
        template_catalog_frame().to_excel(writer, sheet_name="업무템플릿", index=False)
        template_usage_frame().to_excel(writer, sheet_name="명령예시", index=False)
        pd.DataFrame(
            [
                {"단계": 1, "할 일": "00_샘플_둘러보기.xlsx에서 샘플순서 시트를 봅니다."},
                {"단계": 2, "할 일": "03_제출자료_수합결과.xlsx의 자동추천근거 시트를 봅니다."},
                {"단계": 3, "할 일": "04_전후파일_검증결과.xlsx의 후파일_메모 시트를 봅니다."},
                {"단계": 4, "할 일": "05_월별표_목록형변환.xlsx의 결과 시트를 봅니다."},
                {"단계": 5, "할 일": "06_피벗요약표_결과.xlsx의 피벗요약 시트를 봅니다."},
            ]
        ).to_excel(writer, sheet_name="추천동선", index=False)
        style_workbook(writer.book)


def generate_demo_reports(output_dir: Path, samples_dir: Path) -> list[Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    for old_output in output_dir.glob("*.xlsx"):
        old_output.unlink()

    writer = ReportWriter()
    write_demo_tour(output_dir)
    tools = AdminWorkbookTools()
    merge_samples = samples_dir / "03_merge_files"

    PrivacyMaskingEngine().write_xlsx(
        samples_dir / "01_privacy_masking" / "citizen_service_requests.csv",
        output_dir / "01_개인정보_마스킹결과.xlsx",
    )

    tools.write_split_workbook(
        samples_dir / "02_split_sheets" / "budget_execution.csv",
        output_dir / "02_분류별_시트나누기.xlsx",
        split_column="부서",
    )

    consolidated = ConsolidationEngine().consolidate_folder(
        merge_samples / "row_merge_school_submissions",
        template="school_submission_consolidation",
    )
    writer.write_xlsx(consolidated, output_dir / "03_제출자료_수합결과.xlsx", include_privacy_scan=False)

    diff = WorkbookDiffEngine().compare_files(
        samples_dir / "04_before_after_validation" / "payment_before.csv",
        samples_dir / "04_before_after_validation" / "payment_after.csv",
    )
    WorkbookDiffReportWriter().write_xlsx(diff, output_dir / "04_전후파일_검증결과.xlsx")

    horizontal_source = load_table(samples_dir / "05_horizontal_table" / "monthly_budget_wide.csv")
    horizontal_engine = HorizontalTableEngine()
    detection = horizontal_engine.detect(horizontal_source)
    converted = horizontal_engine.wide_to_long(
        horizontal_source,
        id_columns=[column for column in horizontal_source.columns if column not in detection.value_columns],
        value_columns=detection.value_columns,
    )
    horizontal = JobResult(
        result_frame=converted,
        summary={
            "workflow": "월별표 목록형 변환",
            "row_count": len(converted),
            "auto_value_columns": ", ".join(detection.value_columns),
        },
    )
    writer.write_xlsx(horizontal, output_dir / "05_월별표_목록형변환.xlsx")

    tools.write_pivot_workbook(
        samples_dir / "06_pivot_summary" / "budget_execution.csv",
        output_dir / "06_피벗요약표_결과.xlsx",
        row_column="부서",
        column_column="월",
        value_column="금액",
        aggregation="합계",
    )
    order_source = load_table(samples_dir / "07_organization_order" / "department_tasks.csv")
    order_result = OrganizationOrderSorter().sort_frame(
        order_source,
        "부서",
        ["기획조정실", "총무과", "인사과", "예산과", "복지정책과", "민원봉사과", "홍보담당관", "감사담당관"],
    )
    writer.write_xlsx(
        order_result,
        output_dir / "07_사용자지정순서_정렬결과.xlsx",
        mark_result_cells=False,
        include_privacy_scan=False,
    )
    return sorted(output_dir.glob("*.xlsx"))


def split_columns(text: str) -> list[str]:
    return [part.strip() for part in text.split(",") if part.strip()]


class LocalApp:
    def __init__(self, root: Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1020x820")
        self.root.minsize(900, 680)
        self.root.configure(bg="#F4F7FA")
        self.base_dir = app_base_dir()
        settings_dir = Path(os.environ.get("LOCALAPPDATA", str(Path.home() / ".vhlookup"))) / "VHLookup"
        self.settings_store = SettingsStore(settings_dir / "settings.sqlite3")
        self.output_dir = self.base_dir / "outputs"
        self.output_dir.mkdir(exist_ok=True)
        self.last_output_dir = self.output_dir

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("App.TFrame", background="#F4F7FA")
        style.configure("Panel.TFrame", background="#FFFFFF", relief="flat")
        style.configure("Header.TFrame", background="#1F6F5F")
        style.configure("HeaderTitle.TLabel", background="#1F6F5F", foreground="#FFFFFF", font=("", 20, "bold"), padding=4)
        style.configure("HeaderSub.TLabel", background="#1F6F5F", foreground="#D7F3EE", font=("", 10), padding=4)
        style.configure("Section.TLabel", background="#F4F7FA", foreground="#17324D", font=("", 12, "bold"))
        style.configure("Action.TFrame", background="#FFFFFF")
        style.configure("ActionTitle.TLabel", background="#FFFFFF", foreground="#17324D", font=("", 10, "bold"))
        style.configure("ActionDesc.TLabel", background="#FFFFFF", foreground="#526173", font=("", 9))
        style.configure("Status.TLabel", background="#F4F7FA", foreground="#17324D", font=("", 9, "bold"))
        style.configure("Credit.TLabel", background="#F4F7FA", foreground="#6B7280", font=("", 8))
        style.configure("Footer.TButton", padding=(10, 4), font=("", 9), anchor="center")
        style.configure("TButton", padding=(10, 7), font=("", 9))
        style.configure("Action.TButton", padding=(12, 8), font=("", 9, "bold"))
        style.map("Action.TButton", background=[("active", "#DCEFEA")])

        self.status = StringVar(value="준비됨")
        self._build()

    def _build(self) -> None:
        top = ttk.Frame(self.root, padding=14, style="App.TFrame")
        top.pack(fill="both", expand=True)

        header = ttk.Frame(top, padding=(18, 16), style="Header.TFrame")
        header.pack(fill="x")
        ttk.Label(header, text=APP_DISPLAY_NAME, style="HeaderTitle.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="엑셀 수합, 대조, 검증, 월별표 목록형 변환, 피벗 요약을 로컬 PC에서 처리합니다. 원본 파일은 수정하지 않습니다.",
            style="HeaderSub.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        ttk.Label(top, text="실행할 작업", style="Section.TLabel").pack(anchor="w", pady=(14, 6))

        actions = ttk.Frame(top, padding=10, style="Panel.TFrame")
        actions.pack(fill="x")
        self._action_button(
            actions,
            "1. 개인정보 마스킹",
            "개인정보 컬럼을 자동 인식해 체크박스로 확인/추가한 뒤, 값을 글자 수만큼 *로 가린 새 엑셀을 만듭니다.",
            self.quick_privacy_mask,
        )
        self._action_button(
            actions,
            "2. 분류별 시트 나누기",
            "부서, 기관명, 상태 같은 열을 기준으로 분류별 시트를 앞쪽에 만듭니다.",
            self.quick_split_sheets,
        )
        self._action_button(
            actions,
            "3. 엑셀/CSV 파일 여러 개 합치기",
            "파일 구조를 보고 행/열 합치기를 자동 추천하고, 기준열을 직접 선택해 합칠 수도 있습니다.",
            self.quick_consolidate,
        )
        self._action_button(
            actions,
            "4. 전/후 파일 검증",
            "수정 전/후 파일을 비교하고, 달라진 셀에 색과 메모를 남깁니다.",
            self.quick_diff_workbooks,
        )
        self._action_button(
            actions,
            "5. 월별표 목록형 변환",
            "1월, 2월처럼 옆으로 펼쳐진 월별 열을 열 기준/값 목록으로 풉니다.",
            self.quick_horizontal,
        )
        self._action_button(
            actions,
            "6. 피벗 요약표 만들기",
            "선택한 여러 시트를 합친 뒤 부서/기관/월별 건수, 합계, 평균 요약표를 만듭니다.",
            self.quick_pivot_summary,
        )

        self._action_button(
            actions,
            "7. 사용자 지정 순서 정렬",
            "파일을 올린 뒤 컬럼을 고르고, 그 컬럼 안의 값을 원하는 순서로 움직여 행 순서를 정리합니다.",
            self.quick_organization_order,
        )
        self._action_button(
            actions,
            "8. 여러 시트 합치기",
            "한 엑셀 파일에서 선택한 여러 시트를 아래로 이어 붙이고, 각 행의 원본 시트명을 남깁니다.",
            self.quick_merge_sheets,
        )

        ttk.Label(top, text="실행 상태", style="Section.TLabel").pack(anchor="w", pady=(14, 6))


        log_frame = ttk.Frame(top, padding=10, style="Panel.TFrame")
        log_frame.pack(fill="both", expand=True)
        self.log = Text(
            log_frame,
            height=8,
            wrap="word",
            relief="flat",
            bg="#FBFCFE",
            fg="#17324D",
            insertbackground="#17324D",
            padx=10,
            pady=8,
        )
        self.log.pack(fill="both", expand=True)
        bottom = ttk.Frame(top, style="App.TFrame")
        bottom.pack(fill="x", pady=(8, 0))
        ttk.Label(bottom, textvariable=self.status, style="Status.TLabel").pack(side="left")
        ttk.Label(bottom, text="By. HRKIM", style="Credit.TLabel").pack(side="right", padx=(12, 0))
        ttk.Button(
            bottom,
            text="최근 저장 폴더 열기",
            command=lambda: self.open_folder(self.last_output_dir),
            style="Footer.TButton",
        ).pack(side="right")

    def _action_button(self, parent, title: str, description: str, command) -> None:
        row = ttk.Frame(parent, padding=(8, 7), style="Action.TFrame")
        row.pack(fill="x", pady=3)
        button = ttk.Button(row, text=title, command=command, width=30, style="Action.TButton")
        button.pack(side="left", anchor="n")
        text_box = ttk.Frame(row, style="Action.TFrame")
        text_box.pack(side="left", fill="x", expand=True, padx=(12, 0))
        ttk.Label(text_box, text=title.split(". ", 1)[-1], style="ActionTitle.TLabel").pack(anchor="w")
        ttk.Label(text_box, text=description, wraplength=650, justify="left", style="ActionDesc.TLabel").pack(anchor="w", pady=(2, 0))

    def _timestamped_output(self, base_name: str) -> Path:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        return self.output_dir / f"{base_name}_{stamp}.xlsx"

    def _ask_save_path_or_none(self, title: str, base_name: str, sources: Sequence[Path] = ()) -> Path | None:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        selected = filedialog.asksaveasfilename(
            title=title,
            initialdir=self.output_dir,
            initialfile=f"{base_name}_{stamp}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not selected:
            return None
        output = Path(selected)
        if output.suffix.lower() != ".xlsx":
            # "2026.12 급여"는 점 뒤를 확장자로 보고 자르지 않는다.
            stem = output.stem if output.suffix.lower() in {".csv", ".xls", ".xlsm"} else output.name
            output = output.with_name(f"{stem}.xlsx")
            # 저장 창은 입력한 이름만 확인했으므로 바뀐 이름은 여기서 묻는다.
            if (
                output.exists()
                and not is_source_file(output, sources)
                and not messagebox.askyesno(APP_TITLE, f"{output.name} 파일이 이미 있습니다. 덮어쓸까요?")
            ):
                return None
        if is_source_file(output, sources):
            messagebox.showwarning(
                APP_TITLE, f"{output.name}은(는) 지금 작업하는 원본 파일입니다.\n결과를 저장할 다른 파일 이름을 지정하세요."
            )
            return LocalApp._ask_save_path_or_none(self, title, base_name, sources)
        return output

    def _ask_folder_or_none(self, title: str) -> Path | None:
        selected = filedialog.askdirectory(title=title, initialdir=self.base_dir)
        return Path(selected) if selected else None

    def _ask_file_or_none(self, title: str) -> Path | None:
        selected = filedialog.askopenfilename(
            title=title,
            initialdir=self.base_dir,
            filetypes=[("Excel/CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
        )
        return Path(selected) if selected else None

    def _ask_files_or_none(self, title: str) -> list[Path]:
        selected = filedialog.askopenfilenames(
            title=title,
            initialdir=self.base_dir,
            filetypes=[("Excel/CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
        )
        return [Path(path) for path in selected]

    def quick_privacy_mask(self) -> None:
        file_path = self._ask_file_or_none("개인정보를 마스킹할 엑셀/CSV 파일을 선택하세요")
        if not file_path:
            return

        # 앞부분만 보고 고르면 뒤쪽 행에만 있는 연락처를 놓친다. 전체를 읽어 찾는다.
        def find_columns(progress):
            engine = PrivacyMaskingEngine()
            progress(10, "원본 파일 읽는 중")
            table, _metadata = engine.load_table(file_path)
            progress(60, "개인정보가 든 컬럼 찾는 중")
            return [str(column) for column in table.columns], engine.detect_maskable_columns(table)

        self._run_with_progress(
            "개인정보 컬럼 찾기", find_columns, on_done=lambda found: self._mask_chosen_columns(file_path, *found)
        )

    def _mask_chosen_columns(self, file_path: Path, columns: list[str], detected: dict[str, list[str]]) -> None:
        selected_columns = self._choose_mask_columns_dialog(columns, detected)
        if selected_columns is None:
            return
        if not selected_columns:
            messagebox.showwarning(APP_TITLE, "마스킹할 컬럼을 1개 이상 체크해주세요.")
            return
        output = self._ask_save_path_or_none("마스킹 결과를 저장할 위치를 선택하세요", "개인정보_마스킹결과", (file_path,))
        if not output:
            return

        notices: list[str] = []

        def job(progress):
            PrivacyMaskingEngine().write_xlsx(
                file_path,
                output,
                selected_columns=selected_columns,
                progress_callback=progress,
                notices=notices,
            )
            return [output]

        self._run_with_progress("개인정보 마스킹", job, open_path=output.parent, notices=notices)

    def _choose_mask_columns_dialog(
        self,
        columns: list[str],
        detected: dict[str, list[str]],
    ) -> list[str] | None:
        dialog = Toplevel(self.root)
        dialog.title("마스킹할 컬럼 선택")
        dialog.geometry("620x560")
        dialog.transient(self.root)
        dialog.grab_set()

        result: dict[str, list[str] | None] = {"value": None}
        variables: dict[str, BooleanVar] = {}

        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)
        ttk.Label(
            frame,
            text="자동 인식된 개인정보 컬럼은 미리 체크되어 있습니다.",
            font=("", 11, "bold"),
        ).pack(anchor="w")
        ttk.Label(
            frame,
            text="체크를 해제해 마스킹에서 빼거나, 다른 컬럼을 체크해 추가할 수 있습니다.\n체크된 컬럼의 값은 글자 수만큼 *로 바뀝니다.",
            justify="left",
            foreground="#526173",
        ).pack(anchor="w", pady=(4, 10))

        list_box = ttk.Frame(frame)
        list_box.pack(fill="both", expand=True)
        inner, _canvas = self._scrollable_frame(list_box)
        for row_index, column in enumerate(columns):
            variable = BooleanVar(value=column in detected)
            variables[column] = variable
            if column in detected:
                label = f"{column}  (자동 인식: {', '.join(detected[column])})"
            else:
                label = column
            ttk.Checkbutton(inner, text=label, variable=variable).grid(
                row=row_index, column=0, sticky="w", padx=4, pady=2
            )
        inner.columnconfigure(0, weight=1)

        def set_all(value: bool) -> None:
            for variable in variables.values():
                variable.set(value)

        def set_detected_only() -> None:
            for column, variable in variables.items():
                variable.set(column in detected)

        def confirm() -> None:
            result["value"] = [column for column in columns if variables[column].get()]
            dialog.destroy()

        def cancel() -> None:
            result["value"] = None
            dialog.destroy()

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(12, 0))
        ttk.Button(button_row, text="전체 체크", command=lambda: set_all(True)).pack(side="left")
        ttk.Button(button_row, text="전체 해제", command=lambda: set_all(False)).pack(side="left", padx=(8, 0))
        ttk.Button(button_row, text="자동 인식만", command=set_detected_only).pack(side="left", padx=(8, 0))
        ttk.Button(button_row, text="취소", command=cancel).pack(side="right")
        ttk.Button(button_row, text="이 컬럼들 마스킹", command=confirm).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        self.root.wait_window(dialog)
        return result["value"]

    def quick_split_sheets(self) -> None:
        file_path = self._ask_file_or_none("분류별로 나눌 엑셀/CSV 파일을 선택하세요")
        if not file_path:
            return

        tools = AdminWorkbookTools()
        try:
            table, _metadata = tools.load_table(file_path, max_rows=PREVIEW_LOAD_ROW_LIMIT)
            inferred_column = tools.infer_split_column(table)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, error_text(exc))
            return

        selected_column = self._choose_column_dialog(
            title="분류 기준 열 선택",
            message="어떤 열 기준으로 시트를 나눌까요?",
            columns=[str(column) for column in table.columns],
            initial=inferred_column,
        )
        if not selected_column:
            return
        output = self._ask_save_path_or_none("분류별 시트 결과를 저장할 위치를 선택하세요", "분류별_시트나누기", (file_path,))
        if not output:
            return

        notices: list[str] = []

        def job(progress):
            split_result = tools.write_split_workbook(file_path, output, selected_column, progress_callback=progress)
            if split_result.left_out_message:
                notices.append(split_result.left_out_message)
            progress(100, f"{split_result.sheet_count}개 시트 생성 완료")
            return [output]

        self._run_with_progress("분류별 시트 나누기", job, open_path=output.parent, notices=notices)

    def quick_merge_sheets(self) -> None:
        file_path = self._ask_file_or_none("시트를 합칠 엑셀 파일을 선택하세요")
        if not file_path:
            return

        tools = AdminWorkbookTools()
        try:
            sheet_names = list(tools.list_sheet_names(file_path))
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"파일의 시트 목록을 읽을 수 없습니다.\n{error_text(exc)}")
            return
        if len(sheet_names) < 2:
            messagebox.showwarning(APP_TITLE, "시트 합치기는 시트가 2개 이상인 엑셀 파일에서 사용할 수 있습니다.")
            return

        selected_sheets = self._choose_sheets_dialog(
            title="합칠 시트 선택",
            message="아래로 이어 붙일 시트를 2개 이상 선택하세요. 서로 없는 컬럼은 빈칸으로 남습니다.",
            sheet_names=sheet_names,
            minimum=2,
        )
        if not selected_sheets:
            return
        output = self._ask_save_path_or_none("시트 합치기 결과를 저장할 위치를 선택하세요", "시트합치기_결과", (file_path,))
        if not output:
            return
        notices: list[str] = []

        def job(progress):
            result = tools.write_merged_sheets_workbook(
                file_path,
                output,
                sheet_names=selected_sheets,
                progress_callback=progress,
            )
            progress(100, f"{len(result.sheet_names)}개 시트, {result.row_count}행 합치기 완료")
            if result.total_row_count:
                notices.append(
                    f"원본에 있던 합계 줄 {result.total_row_count}개가 함께 들어갔습니다. "
                    "합친 표에서 다시 더할 때는 빼세요. 어느 시트인지는 확인사항 시트에 있습니다."
                )
            return [output]

        self._run_with_progress("여러 시트 합치기", job, open_path=output.parent, notices=notices)

    def _choose_sheets_dialog(
        self,
        title: str,
        message: str,
        sheet_names: list[str],
        minimum: int = 1,
    ) -> list[str] | None:
        dialog = Toplevel(self.root)
        dialog.title(title)
        dialog.geometry("560x480")
        dialog.transient(self.root)
        dialog.grab_set()

        result: dict[str, list[str] | None] = {"value": None}
        status = StringVar()
        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=message, font=("", 11, "bold"), wraplength=510, justify="left").pack(
            anchor="w", pady=(0, 10)
        )

        list_frame = ttk.Frame(frame)
        list_frame.pack(fill="both", expand=True)
        sheet_list = Listbox(list_frame, selectmode="extended", exportselection=False)
        sheet_list.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=sheet_list.yview)
        scrollbar.pack(side="right", fill="y")
        sheet_list.configure(yscrollcommand=scrollbar.set)
        for sheet_name in sheet_names:
            sheet_list.insert(END, sheet_name)
        if sheet_names:
            sheet_list.selection_set(0, END)

        def update_status(_event=None) -> None:
            status.set(f"전체 {len(sheet_names)}개 중 {len(sheet_list.curselection())}개 선택")

        def set_all(selected: bool) -> None:
            sheet_list.selection_set(0, END) if selected else sheet_list.selection_clear(0, END)
            update_status()

        def confirm() -> None:
            selected = [sheet_names[index] for index in sheet_list.curselection()]
            if len(selected) < minimum:
                messagebox.showwarning(APP_TITLE, f"시트를 {minimum}개 이상 선택하세요.", parent=dialog)
                return
            result["value"] = selected
            dialog.destroy()

        def cancel() -> None:
            result["value"] = None
            dialog.destroy()

        sheet_list.bind("<<ListboxSelect>>", update_status)
        ttk.Label(frame, textvariable=status, foreground="#526173").pack(anchor="w", pady=(8, 0))
        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(12, 0))
        ttk.Button(button_row, text="전체 선택", command=lambda: set_all(True)).pack(side="left")
        ttk.Button(button_row, text="전체 해제", command=lambda: set_all(False)).pack(side="left", padx=(8, 0))
        ttk.Button(button_row, text="취소", command=cancel).pack(side="right")
        ttk.Button(button_row, text="선택한 시트 합치기", command=confirm).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        update_status()
        self.root.wait_window(dialog)
        return result["value"]

    def _choose_column_dialog(
        self,
        title: str,
        message: str,
        columns: list[str],
        initial: str | None = None,
    ) -> str | None:
        dialog = Toplevel(self.root)
        dialog.title(title)
        dialog.geometry("460x180")
        dialog.transient(self.root)
        dialog.grab_set()

        selected = StringVar(value=initial if initial in columns else (columns[0] if columns else ""))
        result: dict[str, str | None] = {"value": None}

        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=message, font=("", 11, "bold")).pack(anchor="w", pady=(0, 8))
        combo = ttk.Combobox(frame, textvariable=selected, values=columns, state="readonly")
        combo.pack(fill="x")
        if selected.get():
            combo.set(selected.get())

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(16, 0))

        def confirm() -> None:
            result["value"] = selected.get()
            dialog.destroy()

        def cancel() -> None:
            result["value"] = None
            dialog.destroy()

        ttk.Button(button_row, text="취소", command=cancel).pack(side="right")
        ttk.Button(button_row, text="확인", command=confirm).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        combo.focus_set()
        self.root.wait_window(dialog)
        return result["value"]

    def _write_preview_tree(self, tree: ttk.Treeview, frame: pd.DataFrame, limit: int = 10) -> None:
        for item in tree.get_children():
            tree.delete(item)
        preview = frame.head(limit).copy()
        columns = [str(column) for column in preview.columns]
        tree.configure(columns=columns)
        tree["show"] = "headings"
        for column in columns:
            tree.heading(column, text=column)
            tree.column(column, width=120, minwidth=80, stretch=True)
        for _, row in preview.iterrows():
            tree.insert(END, values=[self._format_preview_value(value, column) for column, value in row.items()])

    def _write_preview_text(self, widget: Text, frame: pd.DataFrame, limit: int = 10) -> None:
        preview = frame.head(limit).copy()
        if preview.empty:
            body = "미리볼 데이터가 없습니다."
        else:
            display_preview = preview.apply(lambda column: column.map(lambda value: self._format_preview_value(value, column.name)))
            body = display_preview.to_string(index=False, max_rows=limit, max_cols=20)
        header = f"미리보기: 총 {len(frame)}행, {len(frame.columns)}열 중 앞 {min(len(frame), limit)}행 표시\n"
        widget.configure(state="normal")
        widget.delete("1.0", END)
        widget.insert(END, header)
        widget.insert(END, "-" * 80 + "\n")
        widget.insert(END, body)
        widget.configure(state="disabled")
        widget.see("1.0")

    def _format_preview_value(self, value: object, column: object = "") -> str:
        if pd.isna(value):
            return ""
        if isinstance(value, bool) or not isinstance(value, Real):
            return str(value)
        number = int(value) if isinstance(value, Integral) else round(float(value), 2)
        comma = "," if shows_thousands(column, number) else ""
        if isinstance(number, int) or number.is_integer():
            return f"{int(number):{comma}}"
        return f"{number:{comma}.2f}".rstrip("0").rstrip(".")

    def _scrollable_frame(self, parent) -> tuple[ttk.Frame, Canvas]:
        canvas = Canvas(parent, highlightthickness=0)
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        window_id = canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        def configure_inner(_event=None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))

        def configure_canvas(event) -> None:
            canvas.itemconfigure(window_id, width=event.width)

        inner.bind("<Configure>", configure_inner)
        canvas.bind("<Configure>", configure_canvas)
        return inner, canvas

    def _confirm_row_merge_preview(self, files: list[Path]) -> dict[str, dict[str, str]] | None:
        preview_load: dict[str, object] = {}

        def job(progress):
            loaded = []
            total_files = max(len(files), 1)
            for file_index, file in enumerate(files, start=1):
                progress(
                    5 + int((file_index - 1) / total_files * 85),
                    f"{file_index}/{len(files)} 파일 미리보기 읽는 중: {file.name}",
                )
                loaded.append((file, load_table(file, max_rows=PREVIEW_LOAD_ROW_LIMIT)))
                progress(
                    5 + int(file_index / total_files * 85),
                    f"{file_index}/{len(files)} 파일 미리보기 읽기 완료: {file.name}",
                )
            progress(100, "행 합치기 미리보기 준비 완료")
            return loaded

        self._run_with_progress(
            "행 합치기 미리보기 준비",
            job,
            on_done=lambda tables: preview_load.setdefault("tables", tables),
            show_success=False,
            wait=True,
        )
        if "tables" not in preview_load:
            return None
        tables = preview_load["tables"]

        labels = file_labels(files)
        base_columns = [str(column) for column in tables[0][1].columns]
        engine = ConsolidationEngine()
        variables: dict[tuple[str, str], StringVar] = {}
        result: dict[str, dict[str, str]] | None = None

        dialog = Toplevel(self.root)
        dialog.title("행 합치기 미리보기 / 컬럼 매칭")
        dialog.geometry("980x680")
        dialog.transient(self.root)
        dialog.grab_set()

        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="예상 결과를 확인하고, 컬럼 매칭이 틀리면 드롭박스로 수정하세요.", font=("", 11, "bold")).pack(
            anchor="w", pady=(0, 8)
        )

        preview_box = ttk.Frame(frame)
        preview_box.pack(fill="both", expand=True)
        preview_tree = ttk.Treeview(preview_box, height=8)
        preview_scroll = ttk.Scrollbar(preview_box, orient="vertical", command=preview_tree.yview)
        preview_scroll.pack(side="right", fill="y")
        preview_tree.pack(side="left", fill="both", expand=True)
        preview_tree.configure(yscrollcommand=preview_scroll.set)

        notebook = ttk.Notebook(frame)
        notebook.pack(fill="both", expand=True, pady=(10, 0))

        for file, table in tables:
            tab = ttk.Frame(notebook)
            notebook.add(tab, text=labels[file][:24])
            inner, _canvas = self._scrollable_frame(tab)
            source_columns = [str(column) for column in table.columns]
            auto_mapping = engine.mapper.map_columns(source_columns, base_columns).target_to_source
            for row_index, target_column in enumerate(base_columns):
                ttk.Label(inner, text=target_column, width=24).grid(row=row_index, column=0, sticky="w", padx=(4, 8), pady=3)
                selected_source = auto_mapping.get(target_column, target_column if target_column in source_columns else "")
                variable = StringVar(value=selected_source)
                variables[(str(file.resolve()), target_column)] = variable
                combo = ttk.Combobox(inner, textvariable=variable, values=["", *source_columns], state="readonly", width=36)
                combo.grid(row=row_index, column=1, sticky="ew", padx=(0, 4), pady=3)
            inner.columnconfigure(1, weight=1)

        def current_mappings() -> dict[str, dict[str, str]]:
            mappings: dict[str, dict[str, str]] = {}
            for file, _table in tables:
                file_key = str(file.resolve())
                mappings[file_key] = {
                    target_column: variable.get()
                    for (path_key, target_column), variable in variables.items()
                    if path_key == file_key and variable.get()
                }
            return mappings

        def preview_frame() -> pd.DataFrame:
            mappings = current_mappings()
            rows = []
            for file, table in tables:
                file_mapping = mappings.get(str(file.resolve()), {})
                for row_number, (_, source_row) in enumerate(table.head(5 if len(tables) < 3 else 3).iterrows(), start=1):
                    row = {"원본 파일명": labels[file], "미리보기 행": row_number}
                    for target_column in base_columns:
                        source_column = file_mapping.get(target_column)
                        row[target_column] = source_row[source_column] if source_column in table.columns else pd.NA
                    rows.append(row)
            return pd.DataFrame(rows)

        def refresh_preview() -> None:
            # 셋째 파일부터 잘리면 열을 잘못 연결해도 모르고 넘어간다.
            preview = preview_frame()
            self._write_preview_tree(preview_tree, preview, limit=len(preview))

        def cancel() -> None:
            nonlocal result
            result = None
            dialog.destroy()

        def confirm() -> None:
            nonlocal result
            result = current_mappings()
            dialog.destroy()

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(10, 0))
        ttk.Button(button_row, text="미리보기 새로고침", command=refresh_preview).pack(side="left")
        ttk.Button(button_row, text="취소", command=cancel).pack(side="right")
        ttk.Button(button_row, text="이 설정으로 실행", command=confirm).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        refresh_preview()
        self.root.wait_window(dialog)
        return result

    def _infer_column_merge_settings(
        self,
        files: list[Path],
        progress_callback=None,
    ) -> tuple[list[tuple[Path, pd.DataFrame]], dict[str, dict[str, object]]]:
        if progress_callback is None:
            progress_callback = lambda _percent, _message: None

        tables = []
        total_files = max(len(files), 1)
        for file_index, file in enumerate(files, start=1):
            progress_callback(
                5 + int((file_index - 1) / total_files * 55),
                f"{file_index}/{len(files)} 파일 미리보기 읽는 중: {file.name}",
            )
            tables.append((file, load_table(file, max_rows=PREVIEW_LOAD_ROW_LIMIT)))
            progress_callback(
                5 + int(file_index / total_files * 55),
                f"{file_index}/{len(files)} 파일 미리보기 읽기 완료: {file.name}",
            )
        if len(tables) < 2:
            progress_callback(100, "열 합치기 미리보기 준비 완료")
            return tables, {}
        base_frame = tables[0][1]
        planner = AutoLookupPlanner()
        settings: dict[str, dict[str, object]] = {}
        plan_total = max(len(tables) - 1, 1)
        for plan_index, (file, table) in enumerate(tables[1:], start=1):
            progress_callback(
                65 + int((plan_index - 1) / plan_total * 30),
                f"{plan_index + 1}번째 파일 키와 붙일 컬럼 찾는 중: {file.name}",
            )
            try:
                plan = planner.infer_lookup_plan(table, base_frame)
                settings[str(file.resolve())] = {
                    "base_key_columns": plan.key_spec.target_columns(),
                    "source_key_columns": plan.key_spec.reference_key_columns,
                    "value_columns": plan.value_columns,
                    "recommendation_confidence": plan.confidence,
                    "recommendation_note": "; ".join(plan.warnings),
                }
            except Exception as exc:
                source_columns = tuple(str(column) for column in table.columns)
                settings[str(file.resolve())] = {
                    "base_key_columns": (),
                    "source_key_columns": (),
                    "value_columns": source_columns[1:] or source_columns[:1],
                    "recommendation_confidence": 0.0,
                    "recommendation_note": f"자동 키 추천 실패: {exc}",
                }
            progress_callback(
                65 + int(plan_index / plan_total * 30),
                f"{plan_index + 1}번째 파일 자동 추천 완료: {file.name}",
            )
        progress_callback(100, "열 합치기 미리보기 준비 완료")
        return tables, settings

    def _confirm_column_merge_preview(self, files: list[Path]) -> dict[str, dict[str, object]] | None:
        preview_load: dict[str, object] = {}

        def job(progress):
            return self._infer_column_merge_settings(files, progress_callback=progress)

        self._run_with_progress(
            "열 합치기 미리보기 준비",
            job,
            on_done=lambda payload: preview_load.setdefault("payload", payload),
            show_success=False,
            wait=True,
        )
        if "payload" not in preview_load:
            return None
        tables, auto_settings = preview_load["payload"]
        if len(tables) < 2:
            messagebox.showwarning(APP_TITLE, "열 합치기는 최소 2개 파일이 필요합니다.")
            return None

        labels = file_labels(files)
        base_columns = [str(column) for column in tables[0][1].columns]
        controls: dict[str, dict[str, object]] = {}
        result: dict[str, dict[str, object]] | None = None

        dialog = Toplevel(self.root)
        dialog.title("열 합치기 미리보기 / 키 컬럼 확인")
        dialog.geometry("980x700")
        dialog.transient(self.root)
        dialog.grab_set()

        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="첫 번째 파일을 기준으로, 나머지 파일의 키 컬럼과 붙일 컬럼을 확인하세요.", font=("", 11, "bold")).pack(
            anchor="w", pady=(0, 8)
        )

        preview_tree = ttk.Treeview(frame, height=8)
        preview_tree.pack(fill="both", expand=True)

        notebook = ttk.Notebook(frame)
        notebook.pack(fill="both", expand=True, pady=(10, 0))

        for file, table in tables[1:]:
            source_columns = [str(column) for column in table.columns]
            setting = auto_settings.get(str(file.resolve()), {})
            base_key = ", ".join(setting.get("base_key_columns", ()))
            source_key = ", ".join(setting.get("source_key_columns", ()))
            value_columns = set(setting.get("value_columns", source_columns[1:]))

            tab = ttk.Frame(notebook, padding=10)
            notebook.add(tab, text=labels[file][:24])
            review_var = StringVar(value="키 점검 중")
            ttk.Label(tab, textvariable=review_var, foreground="#374151", wraplength=860, justify="left").grid(
                row=3, column=0, columnspan=2, sticky="w", pady=(6, 0)
            )
            ttk.Label(tab, text="기준 파일 키 컬럼").grid(row=0, column=0, sticky="w", pady=4)
            base_var = StringVar(value=base_key)
            ttk.Combobox(tab, textvariable=base_var, values=["", *base_columns], state="normal").grid(row=0, column=1, sticky="ew", pady=4)
            ttk.Label(tab, text="이 파일 키 컬럼").grid(row=1, column=0, sticky="w", pady=4)
            source_var = StringVar(value=source_key)
            ttk.Combobox(tab, textvariable=source_var, values=["", *source_columns], state="normal").grid(row=1, column=1, sticky="ew", pady=4)
            ttk.Label(tab, text="복합 키는 쉼표로 구분해 같은 순서로 입력하세요.").grid(
                row=4, column=0, columnspan=2, sticky="w", pady=(4, 0)
            )
            ttk.Label(tab, text="오른쪽에 붙일 컬럼").grid(row=2, column=0, sticky="nw", pady=(10, 4))
            value_list = Listbox(tab, selectmode="multiple", height=10)
            value_list.grid(row=2, column=1, sticky="nsew", pady=(10, 4))
            for source_column in source_columns:
                value_list.insert(END, source_column)
                if source_column in value_columns:
                    value_list.selection_set(END)
            tab.columnconfigure(1, weight=1)
            tab.rowconfigure(2, weight=1)
            controls[str(file.resolve())] = {
                "base": base_var,
                "source": source_var,
                "values": value_list,
                "columns": source_columns,
                "review": review_var,
                "confidence": setting.get("recommendation_confidence", 0.0),
                "note": setting.get("recommendation_note", ""),
                "auto_keys": (tuple(setting.get("base_key_columns", ())), tuple(setting.get("source_key_columns", ()))),
            }

        def current_settings() -> dict[str, dict[str, object]]:
            settings: dict[str, dict[str, object]] = {}
            for file, _table in tables[1:]:
                key = str(file.resolve())
                control = controls[key]
                value_list = control["values"]
                source_columns = control["columns"]
                selected_values = tuple(source_columns[index] for index in value_list.curselection())
                settings[key] = {
                    "base_key_columns": tuple(split_columns(control["base"].get())),
                    "source_key_columns": tuple(split_columns(control["source"].get())),
                    "value_columns": selected_values,
                }
            return settings

        def refresh_preview() -> None:
            try:
                selected_settings = current_settings()
                base_frame = tables[0][1]
                for file, source_frame in tables[1:]:
                    key = str(file.resolve())
                    setting = selected_settings[key]
                    control = controls[key]
                    if not setting["base_key_columns"] or not setting["source_key_columns"]:
                        control["review"].set(control["note"] or "키 컬럼을 직접 선택하세요.")
                        continue
                    key_spec = KeySpec(
                        reference_key_columns=setting["source_key_columns"],
                        target_key_columns=setting["base_key_columns"],
                        normalization=AutoLookupPlanner().infer_key_normalization(
                            source_frame, base_frame, setting["source_key_columns"], setting["base_key_columns"]
                        ),
                    )
                    review = review_key_pair(source_frame, base_frame, key_spec)
                    recommendation = (
                        f"추천 신뢰도 {float(control['confidence']):.0%}"
                        if (setting["base_key_columns"], setting["source_key_columns"]) == control["auto_keys"]
                        else "사용자 선택 키"
                    )
                    control["review"].set(
                        f"앞 {PREVIEW_LOAD_ROW_LIMIT}행 기준 · {recommendation} · "
                        f"키 일치 {review['match_rate']:.0%} · 기준 파일 미일치 {review['unmatched_target_keys']}건 · "
                        f"붙일 파일 키 중복 {review['duplicate_reference_rows']}행 · 빈 키 {review['blank_reference_rows']}행"
                    )
                preview = ConsolidationEngine().merge_files_by_columns(
                    files,
                    merge_plans_by_file=selected_settings,
                    max_rows_per_file=PREVIEW_LOAD_ROW_LIMIT,
                ).result_frame
                self._write_preview_tree(preview_tree, preview, limit=10)
            except Exception as exc:
                self._write_preview_tree(preview_tree, pd.DataFrame([{"미리보기 오류": str(exc)}]), limit=10)

        def cancel() -> None:
            nonlocal result
            result = None
            dialog.destroy()

        def confirm() -> None:
            nonlocal result
            settings = current_settings()
            for setting in settings.values():
                if (not setting["base_key_columns"] or not setting["source_key_columns"]
                        or not setting["value_columns"] or len(setting["base_key_columns"]) != len(setting["source_key_columns"])):
                    messagebox.showwarning(APP_TITLE, "양쪽 키 컬럼을 같은 개수로 선택하고 붙일 컬럼도 지정해주세요.")
                    return
            low_match = []
            for file, source_frame in tables[1:]:
                setting = settings[str(file.resolve())]
                review = review_key_pair(
                    source_frame, tables[0][1],
                    KeySpec(
                        reference_key_columns=setting["source_key_columns"],
                        target_key_columns=setting["base_key_columns"],
                        normalization=AutoLookupPlanner().infer_key_normalization(
                            source_frame, tables[0][1], setting["source_key_columns"], setting["base_key_columns"]
                        ),
                    ),
                )
                if review["match_rate"] < 0.5 or review["duplicate_reference_rows"]:
                    low_match.append(labels[file])
            if low_match and not messagebox.askyesno(
                APP_TITLE,
                "미리보기에서 키 일치율이 낮거나 붙일 파일의 키가 중복됩니다.\n"
                + ", ".join(low_match)
                + "\n이 설정으로 계속하시겠습니까?",
                parent=dialog,
            ):
                return
            result = settings
            dialog.destroy()

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(10, 0))
        ttk.Button(button_row, text="미리보기 새로고침", command=refresh_preview).pack(side="left")
        ttk.Button(button_row, text="취소", command=cancel).pack(side="right")
        ttk.Button(button_row, text="이 설정으로 실행", command=confirm).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        refresh_preview()
        self.root.wait_window(dialog)
        return result

    def _confirm_diff_preview(self, before_path: Path, after_path: Path) -> dict[str, object] | None:
        try:
            before_frame = load_table(before_path, max_rows=PREVIEW_LOAD_ROW_LIMIT)
            after_frame = load_table(after_path, max_rows=PREVIEW_LOAD_ROW_LIMIT)
            engine = WorkbookDiffEngine()
            auto_mapping = engine.suggest_column_mapping(before_frame, after_frame)
            initial_result = engine.compare_files(
                before_path,
                after_path,
                max_rows_per_file=PREVIEW_LOAD_ROW_LIMIT,
            )
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"미리보기를 만들 수 없습니다.\n{error_text(exc)}")
            return None

        before_columns = [str(column) for column in before_frame.columns]
        after_columns = [str(column) for column in after_frame.columns]
        variables: dict[str, StringVar] = {}
        result: dict[str, object] | None = None

        dialog = Toplevel(self.root)
        dialog.title("전/후 파일 검증 미리보기 / 컬럼 매칭")
        dialog.geometry("980x700")
        dialog.transient(self.root)
        dialog.grab_set()

        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="비교 기준열과 전/후 컬럼 매칭을 확인한 뒤 실행하세요.", font=("", 11, "bold")).pack(
            anchor="w", pady=(0, 8)
        )

        basis_row = ttk.Frame(frame)
        basis_row.pack(fill="x", pady=(0, 8))
        ttk.Label(basis_row, text="비교 기준열", width=14).pack(side="left")
        initial_basis = str(initial_result.summary.get("compare_basis", ""))
        initial_key = initial_basis.replace("키 컬럼:", "").strip() if initial_basis.startswith("키 컬럼:") else ""
        key_var = StringVar(value=initial_key)
        ttk.Combobox(basis_row, textvariable=key_var, values=["", *before_columns], state="normal").pack(
            side="left", fill="x", expand=True
        )
        ttk.Label(basis_row, text="복합 키는 쉼표로 구분").pack(side="left", padx=(8, 0))

        preview_tree = ttk.Treeview(frame, height=8)
        preview_tree.pack(fill="both", expand=True)

        review_var = StringVar(value="비교 기준 점검 중")
        ttk.Label(frame, textvariable=review_var, foreground="#374151", wraplength=900, justify="left").pack(
            anchor="w", pady=(5, 0)
        )

        mapping_box = ttk.LabelFrame(frame, text="컬럼 매칭", padding=6)
        mapping_box.pack(fill="both", expand=True, pady=(10, 0))
        inner, _canvas = self._scrollable_frame(mapping_box)
        for row_index, before_column in enumerate(before_columns):
            ttk.Label(inner, text=before_column, width=26).grid(row=row_index, column=0, sticky="w", padx=(4, 8), pady=3)
            selected_after = auto_mapping.get(before_column, before_column if before_column in after_columns else "")
            variable = StringVar(value=selected_after)
            variables[before_column] = variable
            combo = ttk.Combobox(inner, textvariable=variable, values=["", *after_columns], state="readonly", width=36)
            combo.grid(row=row_index, column=1, sticky="ew", padx=(0, 4), pady=3)
        inner.columnconfigure(1, weight=1)

        def current_mapping() -> dict[str, str]:
            return {before_column: variable.get() for before_column, variable in variables.items() if variable.get()}

        def current_key_columns() -> tuple[str, ...]:
            return tuple(split_columns(key_var.get()))

        def refresh_preview() -> None:
            try:
                preview_result = WorkbookDiffEngine().compare_files(
                    before_path,
                    after_path,
                    column_mapping_override=current_mapping(),
                    replace_column_mapping=True,
                    key_columns=current_key_columns(),
                    max_rows_per_file=PREVIEW_LOAD_ROW_LIMIT,
                )
                summary = preview_result.summary
                if summary.get("comparison_warning"):
                    review_var.set("주의: " + str(summary["comparison_warning"]))
                else:
                    review_var.set(
                        f"앞 {PREVIEW_LOAD_ROW_LIMIT}행 기준 · {summary['compare_basis']} · "
                        f"키 일치 {summary.get('key_match_rate', 0):.0%} · "
                        f"추가 {summary['added_row_count']}행 · 누락 {summary['missing_row_count']}행"
                    )
                preview = preview_result.diff_frame
                if preview.empty:
                    preview = pd.DataFrame([{"미리보기": "값 차이가 없습니다.", "비교 기준": preview_result.summary.get("compare_basis", "")}])
                self._write_preview_tree(preview_tree, preview, limit=10)
            except Exception as exc:
                review_var.set(f"비교 기준 확인 필요: {exc}")
                self._write_preview_tree(preview_tree, pd.DataFrame([{"미리보기 오류": str(exc)}]), limit=10)

        def cancel() -> None:
            nonlocal result
            result = None
            dialog.destroy()

        def confirm() -> None:
            nonlocal result
            result = {"mapping": current_mapping(), "key_columns": current_key_columns()}
            dialog.destroy()

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(10, 0))
        ttk.Button(button_row, text="미리보기 새로고침", command=refresh_preview).pack(side="left")
        ttk.Button(button_row, text="취소", command=cancel).pack(side="right")
        ttk.Button(button_row, text="이 설정으로 실행", command=confirm).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        refresh_preview()
        self.root.wait_window(dialog)
        return result

    def quick_consolidate(self) -> None:
        dialog = Toplevel(self.root)
        dialog.title("엑셀/CSV 파일 여러 개 합치기")
        dialog.geometry("980x720")
        dialog.transient(self.root)
        dialog.grab_set()

        auto_key_label = "(자동 추천)"
        files: list[Path] = []
        merge_mode = StringVar(value="auto")
        mode_status = StringVar(value="자동 선택: 파일을 올리면 행/열 합치기를 추천합니다.")
        key_choice = StringVar(value=auto_key_label)
        manual_row_mappings: dict[str, dict[str, str]] | None = None
        manual_column_plans: dict[str, dict[str, object]] | None = None

        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="합칠 파일을 올리고 방향을 선택한 뒤 실행하세요.", font=("", 11, "bold")).pack(
            anchor="w", pady=(0, 8)
        )

        list_frame = ttk.Frame(frame)
        list_frame.pack(fill="x")
        file_list = Listbox(list_frame, height=5)
        file_list.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=file_list.yview)
        scrollbar.pack(side="right", fill="y")
        file_list.configure(yscrollcommand=scrollbar.set)

        def refresh_files() -> None:
            file_list.delete(0, END)
            for index, file in enumerate(files, start=1):
                file_list.insert(END, f"{index}. {file}")

        def refresh_key_options() -> None:
            options = [auto_key_label]
            if files:
                try:
                    first_table = load_table(files[0], max_rows=PREVIEW_LOAD_ROW_LIMIT)
                    options.extend(str(column) for column in first_table.columns)
                except Exception:
                    pass
            key_combo.configure(values=options)
            if key_choice.get() not in options:
                key_choice.set(auto_key_label)

        def add_files() -> None:
            selected = filedialog.askopenfilenames(
                parent=dialog,
                title="합칠 엑셀/CSV 파일들을 선택하세요",
                initialdir=self.base_dir,
                filetypes=[("Excel/CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
            )
            for path in selected:
                file_path = Path(path)
                if file_path not in files:
                    files.append(file_path)
            refresh_files()
            refresh_key_options()
            refresh_preview()

        def clear_files() -> None:
            nonlocal manual_row_mappings, manual_column_plans
            files.clear()
            manual_row_mappings = None
            manual_column_plans = None
            refresh_files()
            refresh_key_options()
            refresh_preview()

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(8, 10))
        ttk.Button(button_row, text="파일 올리기", command=add_files).pack(side="left")
        ttk.Button(button_row, text="목록 비우기", command=clear_files).pack(side="left", padx=(8, 0))

        mode_frame = ttk.LabelFrame(frame, text="합치기 방향", padding=10)
        mode_frame.pack(fill="x")
        ttk.Radiobutton(
            mode_frame,
            text="자동 선택: 파일 구조를 보고 행/열 합치기를 고릅니다.",
            value="auto",
            variable=merge_mode,
        ).pack(anchor="w")
        ttk.Radiobutton(
            mode_frame,
            text="행 합치기: 같은 양식의 여러 파일을 아래로 이어 붙입니다.",
            value="rows",
            variable=merge_mode,
        ).pack(anchor="w", pady=(4, 0))
        ttk.Radiobutton(
            mode_frame,
            text="열 합치기: 공통 키를 찾아 다른 파일의 열을 오른쪽에 붙입니다.",
            value="columns",
            variable=merge_mode,
        ).pack(anchor="w", pady=(4, 0))

        key_row = ttk.Frame(mode_frame)
        key_row.pack(fill="x", pady=(10, 0))
        ttk.Label(key_row, text="기준열", width=8).pack(side="left")
        key_combo = ttk.Combobox(key_row, textvariable=key_choice, values=[auto_key_label], state="readonly", width=30)
        key_combo.pack(side="left")
        ttk.Label(
            key_row,
            text="첫 번째 파일의 열 중에서 선택합니다. 열 합치기는 키 컬럼으로, 행 합치기는 정렬 기준으로 사용합니다.",
            foreground="#526173",
            wraplength=520,
            justify="left",
        ).pack(side="left", padx=(10, 0))
        key_combo.bind("<<ComboboxSelected>>", lambda _event: refresh_preview())

        ttk.Label(mode_frame, textvariable=mode_status, foreground="#374151").pack(anchor="w", pady=(8, 0))

        preview_box = ttk.LabelFrame(frame, text="미리보기", padding=8)
        preview_box.pack(fill="both", expand=True, pady=(10, 0))
        preview_box.rowconfigure(0, weight=1)
        preview_box.columnconfigure(0, weight=1)
        preview_text = Text(preview_box, height=14, wrap="none")
        preview_text.grid(row=0, column=0, sticky="nsew")
        preview_scroll_y = ttk.Scrollbar(preview_box, orient="vertical", command=preview_text.yview)
        preview_scroll_y.grid(row=0, column=1, sticky="ns")
        preview_scroll_x = ttk.Scrollbar(preview_box, orient="horizontal", command=preview_text.xview)
        preview_scroll_x.grid(row=1, column=0, sticky="ew")
        preview_text.configure(
            yscrollcommand=preview_scroll_y.set,
            xscrollcommand=preview_scroll_x.set,
            state="disabled",
        )

        def scaled_progress(progress_callback, start: int, end: int):
            def emit(percent: int, message: str) -> None:
                percent = max(0, min(int(percent), 100))
                progress_callback(start + int(percent / 100 * (end - start)), message)

            return emit

        def selected_key_column() -> str | None:
            value = key_choice.get()
            return value if value and value != auto_key_label else None

        def effective_merge_mode(progress_callback=None) -> str:
            selected = merge_mode.get()
            if selected != "auto":
                return selected
            if len(files) < 2:
                return "rows"
            return ConsolidationEngine().recommend_merge_mode(
                files,
                max_rows_per_file=PREVIEW_LOAD_ROW_LIMIT,
                progress_callback=progress_callback,
            )

        def build_preview_payload(progress_callback=None) -> tuple[pd.DataFrame, str | None, list[str]]:
            if progress_callback is None:
                progress_callback = lambda _percent, _message: None
            if not files:
                return pd.DataFrame([{"안내": "파일 올리기를 눌러 합칠 파일을 선택하세요."}]), None, []
            progress_callback(2, "파일 탑재 미리보기 준비 중")
            mode = effective_merge_mode(scaled_progress(progress_callback, 5, 35))
            preview_progress = scaled_progress(progress_callback, 38, 94)
            key_column = selected_key_column()
            if mode == "columns":
                result = ConsolidationEngine().merge_files_by_columns(
                    files,
                    merge_plans_by_file=manual_column_plans,
                    max_rows_per_file=PREVIEW_LOAD_ROW_LIMIT,
                    preferred_base_key_columns=(key_column,) if key_column else None,
                    progress_callback=preview_progress,
                )
            else:
                result = ConsolidationEngine().consolidate_files(
                    files,
                    template=None,
                    saved_mappings_by_file=manual_row_mappings,
                    max_rows_per_file=PREVIEW_LOAD_ROW_LIMIT,
                    sort_key_columns=[key_column] if key_column else None,
                    progress_callback=preview_progress,
                )
            progress_callback(96, "미리보기 표 정리 중")
            skipped = [str(issue.file_name) for issue in result.issues if issue.issue_type == "file_processing_failed"]
            if result.result_frame.empty:
                return pd.DataFrame([{"안내": "미리볼 데이터가 없습니다.", "확인 필요": len(result.issues)}]), mode, skipped
            return result.result_frame.head(10), mode, skipped

        def refresh_preview() -> None:
            if not files:
                mode_status.set("자동 선택: 파일을 올리면 행/열 합치기를 추천합니다.")
                self._write_preview_text(
                    preview_text,
                    pd.DataFrame([{"안내": "파일 올리기를 눌러 합칠 파일을 선택하세요."}]),
                    limit=10,
                )
                return

            def job(progress):
                try:
                    payload = build_preview_payload(progress)
                    progress(100, "미리보기 표시 준비 완료")
                    return payload
                except Exception as exc:
                    return pd.DataFrame([{"미리보기 오류": error_text(exc)}]), None, []

            def apply_preview(payload) -> None:
                preview, mode, skipped = payload
                if mode:
                    text = "자동 선택 결과: 열 합치기" if mode == "columns" else "자동 선택 결과: 행 합치기"
                    if skipped:
                        text += f". 읽지 못한 파일 {len(skipped)}개는 결과에서 빠집니다: {', '.join(skipped[:3])}" + (" 등" if len(skipped) > 3 else "")
                    mode_status.set(text)
                else:
                    mode_status.set("자동 선택: 파일을 올리면 행/열 합치기를 추천합니다.")
                self._write_preview_text(preview_text, preview, limit=10)

            self._run_with_progress("파일 탑재 미리보기", job, on_done=apply_preview, show_success=False)

        merge_mode.trace_add("write", lambda *_args: refresh_preview())

        def edit_mapping() -> None:
            nonlocal manual_row_mappings, manual_column_plans
            if not files:
                messagebox.showwarning(APP_TITLE, "먼저 합칠 파일을 올려주세요.")
                return
            if effective_merge_mode() == "columns":
                selected = self._confirm_column_merge_preview(files)
                if selected is not None:
                    manual_column_plans = selected
            else:
                selected = self._confirm_row_merge_preview(files)
                if selected is not None:
                    manual_row_mappings = selected
            refresh_preview()

        merge_template_name = StringVar()

        def refresh_merge_templates() -> None:
            merge_template_combo.configure(values=[
                name.removeprefix("column:") for name in self.settings_store.list_mapping_templates("column:")
            ])

        def save_merge_template() -> None:
            if not files or effective_merge_mode() != "columns" or not manual_column_plans:
                messagebox.showinfo(APP_TITLE, "열 합치기의 '컬럼 매칭 수정'에서 설정을 먼저 확인해주세요.", parent=dialog)
                return
            name = simpledialog.askstring("열 합치기 설정 저장", "설정 이름", parent=dialog)
            if not name or not name.strip():
                return
            base_columns = list(load_table(files[0], max_rows=PREVIEW_LOAD_ROW_LIMIT).columns)
            plans = []
            for file in files[1:]:
                source_columns = list(load_table(file, max_rows=PREVIEW_LOAD_ROW_LIMIT).columns)
                plan = manual_column_plans.get(str(file.resolve()))
                if not plan:
                    messagebox.showwarning(APP_TITLE, f"{file.name}의 설정을 찾지 못했습니다.", parent=dialog)
                    return
                plans.append({"source_columns": source_columns, "plan": plan})
            self.settings_store.save_mapping_template(
                "column:" + name.strip(), {"base_columns": base_columns, "plans": plans}
            )
            refresh_merge_templates()
            merge_template_name.set(name.strip())

        def load_merge_template() -> None:
            nonlocal manual_column_plans
            name = merge_template_name.get().strip()
            saved = self.settings_store.load_mapping_template("column:" + name) if name else None
            if not saved or len(files) < 2:
                messagebox.showwarning(APP_TITLE, "파일을 2개 이상 올리고 저장된 설정을 선택해주세요.", parent=dialog)
                return
            plans = saved.get("plans", [])
            if len(plans) != len(files) - 1 or list(load_table(files[0], max_rows=PREVIEW_LOAD_ROW_LIMIT).columns) != saved.get("base_columns"):
                messagebox.showwarning(APP_TITLE, "파일 수 또는 기준 파일의 컬럼 구성이 저장된 설정과 다릅니다.", parent=dialog)
                return
            restored = {}
            for file, entry in zip(files[1:], plans):
                if list(load_table(file, max_rows=PREVIEW_LOAD_ROW_LIMIT).columns) != entry.get("source_columns"):
                    messagebox.showwarning(APP_TITLE, f"{file.name}의 컬럼 구성이 저장된 설정과 다릅니다.", parent=dialog)
                    return
                restored[str(file.resolve())] = entry["plan"]
            manual_column_plans = restored
            merge_mode.set("columns")
            refresh_preview()

        merge_template_row = ttk.Frame(frame)
        merge_template_row.pack(fill="x", pady=(7, 0))
        ttk.Label(merge_template_row, text="저장된 열 합치기 설정").pack(side="left")
        merge_template_combo = ttk.Combobox(merge_template_row, textvariable=merge_template_name, state="readonly", width=22)
        merge_template_combo.pack(side="left", padx=(8, 4))
        ttk.Button(merge_template_row, text="불러오기", command=load_merge_template).pack(side="left")
        ttk.Button(merge_template_row, text="현재 설정 저장", command=save_merge_template).pack(side="left", padx=(8, 0))
        refresh_merge_templates()

        run_row = ttk.Frame(frame)
        run_row.pack(fill="x", pady=(14, 0))

        def cancel() -> None:
            dialog.destroy()

        def execute() -> None:
            if not files:
                messagebox.showwarning(APP_TITLE, "먼저 합칠 파일을 올려주세요.")
                return
            selected_files = list(files)
            selected_mode = effective_merge_mode()
            selected_key = selected_key_column()
            output = self._ask_save_path_or_none(
                "합치기 결과를 저장할 위치를 선택하세요",
                "파일열합치기_결과" if selected_mode == "columns" else "파일행합치기_결과",
                selected_files,
            )
            if not output:
                return
            dialog.destroy()
            notices: list[str] = []

            def job(progress):
                progress(3, "합치기 작업 준비 중")
                if selected_mode == "columns":
                    result = ConsolidationEngine().merge_files_by_columns(
                        selected_files,
                        merge_plans_by_file=manual_column_plans,
                        preferred_base_key_columns=(selected_key,) if selected_key else None,
                        progress_callback=progress,
                    )
                else:
                    result = ConsolidationEngine().consolidate_files(
                        selected_files,
                        template=None,
                        saved_mappings_by_file=manual_row_mappings,
                        sort_key_columns=[selected_key] if selected_key else None,
                        progress_callback=progress,
                    )
                progress(90, "결과 엑셀 저장 중")
                ReportWriter().write_xlsx(result, output, mark_result_cells=True, include_privacy_scan=False)
                notices.extend(skipped_file_notices(result))
                progress(100, "완료")
                return [output]

            label = "열 방향 파일 합치기" if selected_mode == "columns" else "행 방향 파일 합치기"
            self._run_with_progress(label, job, open_path=output.parent, notices=notices)

        ttk.Button(run_row, text="미리보기 새로고침", command=refresh_preview).pack(side="left")
        ttk.Button(run_row, text="컬럼 매칭 수정", command=edit_mapping).pack(side="left", padx=(8, 0))
        ttk.Button(run_row, text="취소", command=cancel).pack(side="right")
        ttk.Button(run_row, text="실행", command=execute).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        refresh_preview()
        self.root.wait_window(dialog)

    def quick_diff_workbooks(self) -> None:
        dialog = Toplevel(self.root)
        dialog.title("전/후 파일 검증")
        dialog.geometry("980x760")
        dialog.transient(self.root)
        dialog.grab_set()

        before_file = StringVar()
        after_file = StringVar()
        manual_settings: dict[str, object] | None = None
        batch_pairs: list[tuple[Path, Path]] = []

        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="수정 전 파일과 수정 후 파일을 올린 뒤 실행하세요.", font=("", 11, "bold")).pack(
            anchor="w", pady=(0, 10)
        )

        def choose(variable: StringVar, title: str) -> None:
            nonlocal manual_settings
            selected = filedialog.askopenfilename(
                parent=dialog,
                title=title,
                initialdir=self.base_dir,
                filetypes=[("Excel/CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
            )
            if selected:
                variable.set(selected)
                manual_settings = None
                refresh_preview()

        def file_row(label: str, variable: StringVar, title: str) -> None:
            row = ttk.Frame(frame)
            row.pack(fill="x", pady=5)
            ttk.Label(row, text=label, width=12).pack(side="left")
            ttk.Entry(row, textvariable=variable).pack(side="left", fill="x", expand=True)
            ttk.Button(row, text="파일 선택", command=lambda: choose(variable, title)).pack(side="left", padx=(8, 0))

        file_row("수정 전", before_file, "수정 전 엑셀/CSV 파일을 선택하세요")
        file_row("수정 후", after_file, "수정 후 엑셀/CSV 파일을 선택하세요")

        pair_row = ttk.Frame(frame)
        pair_row.pack(fill="x", pady=(4, 0))
        pair_list = Listbox(pair_row, height=3)
        pair_list.pack(side="left", fill="x", expand=True)

        def add_pair() -> None:
            if not before_file.get() or not after_file.get():
                messagebox.showwarning(APP_TITLE, "수정 전·후 파일을 모두 선택해주세요.", parent=dialog)
                return
            pair = (Path(before_file.get()), Path(after_file.get()))
            if pair not in batch_pairs:
                batch_pairs.append(pair)
                pair_list.insert(END, f"{len(batch_pairs)}. {pair[0].name} → {pair[1].name}")

        def remove_pair() -> None:
            selected = pair_list.curselection()
            if not selected:
                return
            batch_pairs.pop(selected[0])
            pair_list.delete(0, END)
            for index, pair in enumerate(batch_pairs, start=1):
                pair_list.insert(END, f"{index}. {pair[0].name} → {pair[1].name}")

        pair_buttons = ttk.Frame(pair_row)
        pair_buttons.pack(side="left", padx=(8, 0))
        ttk.Button(pair_buttons, text="현재 쌍 추가", command=add_pair).pack(fill="x")
        ttk.Button(pair_buttons, text="선택 쌍 제거", command=remove_pair).pack(fill="x", pady=(5, 0))

        ttk.Label(
            frame,
            text=(
                "결과의 후파일_메모 시트에서 노란색 셀을 열면 전 값/후 값 메모를 볼 수 있습니다.\n"
                "전에는 있었는데 후 파일에서 없어진 행은 맨 아래에 빨간색 배경과 취소선으로 표시됩니다."
            ),
            justify="left",
            wraplength=620,
        ).pack(anchor="w", pady=(12, 0))

        preview_box = ttk.LabelFrame(frame, text="미리보기", padding=8)
        preview_box.pack(fill="both", expand=True, pady=(10, 0))
        preview_box.rowconfigure(0, weight=1)
        preview_box.columnconfigure(0, weight=1)
        preview_text = Text(preview_box, height=14, wrap="none")
        preview_text.grid(row=0, column=0, sticky="nsew")
        preview_scroll_y = ttk.Scrollbar(preview_box, orient="vertical", command=preview_text.yview)
        preview_scroll_y.grid(row=0, column=1, sticky="ns")
        preview_scroll_x = ttk.Scrollbar(preview_box, orient="horizontal", command=preview_text.xview)
        preview_scroll_x.grid(row=1, column=0, sticky="ew")
        preview_text.configure(
            yscrollcommand=preview_scroll_y.set,
            xscrollcommand=preview_scroll_x.set,
            state="disabled",
        )

        review_status = StringVar(value="파일을 선택하면 비교 기준을 점검합니다.")
        ttk.Label(frame, textvariable=review_status, foreground="#374151", wraplength=900, justify="left").pack(
            anchor="w", pady=(5, 0)
        )
        preview_summary: dict[str, object] = {}
        preview_key_columns: tuple[str, ...] = ()

        def current_preview_settings() -> dict[str, object]:
            return manual_settings or {"mapping": {}, "key_columns": ()}

        def build_preview_frame() -> pd.DataFrame:
            nonlocal preview_key_columns
            preview_key_columns = ()
            if not before_file.get() or not after_file.get():
                return pd.DataFrame([{"안내": "수정 전 파일과 수정 후 파일을 모두 선택하세요."}])
            settings = current_preview_settings()
            result = WorkbookDiffEngine().compare_files(
                Path(before_file.get()),
                Path(after_file.get()),
                column_mapping_override=settings["mapping"],
                replace_column_mapping=manual_settings is not None,
                key_columns=settings["key_columns"],
                max_rows_per_file=PREVIEW_LOAD_ROW_LIMIT,
            )
            preview_summary.clear()
            preview_summary.update(result.summary)
            preview_key_columns = result.key_columns
            if result.summary.get("comparison_warning"):
                review_status.set("주의: " + str(result.summary["comparison_warning"]))
            else:
                review_status.set(
                    f"앞 {PREVIEW_LOAD_ROW_LIMIT}행 기준 · {result.summary['compare_basis']} · "
                    f"키 일치 {result.summary.get('key_match_rate', 0):.0%} · "
                    f"추가 {result.summary['added_row_count']}행 · 누락 {result.summary['missing_row_count']}행"
                )
            if result.summary.get("sheet_notice"):
                review_status.set(f"{review_status.get()}\n{result.summary['sheet_notice']}")
            if result.diff_frame.empty:
                return pd.DataFrame(
                    [
                        {
                            "미리보기": "값 차이가 없습니다.",
                            "비교 기준": result.summary.get("compare_basis", ""),
                            "행 차이": result.summary.get("missing_row_count", 0)
                            + result.summary.get("added_row_count", 0),
                            "컬럼 차이": result.summary.get("before_only_column_count", 0)
                            + result.summary.get("after_only_column_count", 0),
                        }
                    ]
                )
            return result.diff_frame.head(10)

        def refresh_preview() -> None:
            try:
                self._write_preview_text(preview_text, build_preview_frame(), limit=10)
            except Exception as exc:
                preview_summary.clear()
                review_status.set(f"비교 기준 확인 필요: {exc}")
                self._write_preview_text(preview_text, pd.DataFrame([{"미리보기 오류": str(exc)}]), limit=10)

        def edit_mapping() -> None:
            nonlocal manual_settings
            if not before_file.get() or not after_file.get():
                messagebox.showwarning(APP_TITLE, "수정 전 파일과 수정 후 파일을 모두 선택해주세요.")
                return
            selected = self._confirm_diff_preview(Path(before_file.get()), Path(after_file.get()))
            if selected is not None:
                manual_settings = selected
            refresh_preview()

        template_name = StringVar()

        def refresh_templates() -> None:
            names = [name.removeprefix("diff:") for name in self.settings_store.list_mapping_templates("diff:")]
            template_combo.configure(values=names)

        def save_template() -> None:
            if manual_settings is None:
                messagebox.showinfo(APP_TITLE, "먼저 '컬럼 매칭 수정'에서 기준열과 컬럼을 확인해주세요.", parent=dialog)
                return
            name = simpledialog.askstring("검증 설정 저장", "설정 이름", parent=dialog)
            if not name or not name.strip():
                return
            name = name.strip()
            self.settings_store.save_mapping_template(
                "diff:" + name,
                {"mapping": manual_settings["mapping"], "key_columns": list(manual_settings["key_columns"])},
            )
            refresh_templates()
            template_name.set(name)

        def load_template() -> None:
            nonlocal manual_settings
            name = template_name.get().strip()
            saved = self.settings_store.load_mapping_template("diff:" + name) if name else None
            if not saved:
                messagebox.showwarning(APP_TITLE, "불러올 설정을 선택해주세요.", parent=dialog)
                return
            if not before_file.get() or not after_file.get():
                messagebox.showwarning(APP_TITLE, "수정 전·후 파일을 먼저 선택해주세요.", parent=dialog)
                return
            before_columns = set(load_table(Path(before_file.get()), max_rows=PREVIEW_LOAD_ROW_LIMIT).columns)
            after_columns = set(load_table(Path(after_file.get()), max_rows=PREVIEW_LOAD_ROW_LIMIT).columns)
            mapping = saved.get("mapping", {})
            key_columns = tuple(saved.get("key_columns", ()))
            if not isinstance(mapping, dict) or any(key not in before_columns or value not in after_columns for key, value in mapping.items()) or any(key not in before_columns for key in key_columns):
                messagebox.showwarning(APP_TITLE, "저장된 설정의 컬럼이 현재 파일과 다릅니다. 컬럼 매칭을 다시 확인해주세요.", parent=dialog)
                return
            manual_settings = {"mapping": mapping, "key_columns": key_columns}
            refresh_preview()

        template_row = ttk.Frame(frame)
        template_row.pack(fill="x", pady=(8, 0))
        ttk.Label(template_row, text="저장된 검증 설정").pack(side="left")
        template_combo = ttk.Combobox(template_row, textvariable=template_name, state="readonly", width=26)
        template_combo.pack(side="left", padx=(8, 4))
        ttk.Button(template_row, text="불러오기", command=load_template).pack(side="left")
        ttk.Button(template_row, text="현재 설정 저장", command=save_template).pack(side="left", padx=(8, 0))
        refresh_templates()

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(18, 0))

        def cancel() -> None:
            dialog.destroy()

        def execute() -> None:
            if not before_file.get() or not after_file.get():
                messagebox.showwarning(APP_TITLE, "수정 전 파일과 수정 후 파일을 모두 선택해주세요.")
                return
            before_path = Path(before_file.get())
            after_path = Path(after_file.get())
            preview_settings = current_preview_settings()
            if preview_summary.get("comparison_warning") and not messagebox.askyesno(
                APP_TITLE,
                str(preview_summary["comparison_warning"]) + "\n이 기준으로 계속하시겠습니까?",
                parent=dialog,
            ):
                return
            output = self._ask_save_path_or_none(
                "전/후 검증 결과를 저장할 위치를 선택하세요", "전후파일_검증결과", (before_path, after_path)
            )
            if not output:
                return
            dialog.destroy()
            notices: list[str] = []

            def job(progress):
                result = WorkbookDiffEngine().compare_files(
                    before_path,
                    after_path,
                    column_mapping_override=preview_settings["mapping"],
                    replace_column_mapping=manual_settings is not None,
                    key_columns=preview_settings["key_columns"],
                    progress_callback=progress,
                    expected_key_columns=preview_key_columns,
                )
                progress(85, "검증 결과 엑셀 저장 중")
                WorkbookDiffReportWriter().write_xlsx(result, output)
                if result.summary.get("sheet_notice"):
                    notices.append(result.summary["sheet_notice"])
                progress(100, "완료")
                return [output]

            self._run_with_progress("전/후 파일 검증", job, open_path=output.parent, notices=notices)

        def execute_batch() -> None:
            if not batch_pairs:
                messagebox.showwarning(APP_TITLE, "'현재 쌍 추가'로 검증할 파일 쌍을 목록에 넣어주세요.", parent=dialog)
                return
            settings = current_preview_settings()
            for before_path, after_path in batch_pairs:
                try:
                    before_columns = set(load_table(before_path, max_rows=PREVIEW_LOAD_ROW_LIMIT).columns)
                    after_columns = set(load_table(after_path, max_rows=PREVIEW_LOAD_ROW_LIMIT).columns)
                    if any(key not in before_columns for key in settings["key_columns"]):
                        raise ValueError("저장된 비교 기준열이 없습니다.")
                    if any(key not in before_columns or value not in after_columns for key, value in settings["mapping"].items()):
                        raise ValueError("저장된 컬럼 매칭이 현재 파일과 다릅니다.")
                    sample = WorkbookDiffEngine().compare_files(
                        before_path, after_path,
                        column_mapping_override=settings["mapping"],
                        replace_column_mapping=manual_settings is not None,
                        key_columns=settings["key_columns"],
                        max_rows_per_file=PREVIEW_LOAD_ROW_LIMIT,
                    )
                    if sample.summary.get("comparison_warning"):
                        raise ValueError("고유한 비교 기준열이 없어 행 순서 비교가 필요합니다. 기준열을 직접 지정하세요.")
                except Exception as exc:
                    messagebox.showwarning(APP_TITLE, f"{before_path.name} / {after_path.name}: {exc}", parent=dialog)
                    return
            selected_dir = filedialog.askdirectory(parent=dialog, title="일괄 검증 결과를 저장할 폴더를 선택하세요", initialdir=self.base_dir)
            if not selected_dir:
                return
            output_dir = Path(selected_dir)
            pairs = list(batch_pairs)
            dialog.destroy()
            notices: list[str] = []

            def job(progress):
                return write_batch_diffs(
                    pairs,
                    output_dir,
                    column_mapping_override=settings["mapping"],
                    replace_column_mapping=manual_settings is not None,
                    key_columns=settings["key_columns"],
                    progress_callback=progress,
                    notices=notices,
                )

            self._run_with_progress("전/후 파일 일괄 검증", job, open_path=output_dir, notices=notices)

        ttk.Button(button_row, text="미리보기 새로고침", command=refresh_preview).pack(side="left")
        ttk.Button(button_row, text="컬럼 매칭 수정", command=edit_mapping).pack(side="left", padx=(8, 0))
        ttk.Button(button_row, text="취소", command=cancel).pack(side="right")
        ttk.Button(button_row, text="목록 일괄 실행", command=execute_batch).pack(side="right", padx=(0, 8))
        ttk.Button(button_row, text="실행", command=execute).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        refresh_preview()
        self.root.wait_window(dialog)

    def quick_horizontal(self) -> None:
        dialog = Toplevel(self.root)
        dialog.title("월별표 목록형 변환")
        dialog.geometry("980x700")
        dialog.transient(self.root)
        dialog.grab_set()

        file_path = StringVar()
        id_columns_text = StringVar()
        table_frame: pd.DataFrame | None = None
        detected_value_columns: tuple[str, ...] = ()

        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)
        ttk.Label(
            frame,
            text="월별/분기별로 옆으로 펼쳐진 열을 목록형 자료로 바꿉니다.",
            font=("", 11, "bold"),
        ).pack(anchor="w", pady=(0, 10))

        file_row = ttk.Frame(frame)
        file_row.pack(fill="x", pady=5)
        ttk.Label(file_row, text="원본 파일", width=12).pack(side="left")
        ttk.Entry(file_row, textvariable=file_path).pack(side="left", fill="x", expand=True)

        option_box = ttk.LabelFrame(frame, text="목록형 변환 기준", padding=10)
        option_box.pack(fill="x", pady=(10, 0))
        ttk.Label(option_box, text="행 기준 컬럼").pack(anchor="w")
        ttk.Entry(option_box, textvariable=id_columns_text).pack(fill="x", pady=(4, 0))
        ttk.Label(
            option_box,
            text="비워두면 1월, 2월 같은 월/분기 값 열을 제외한 나머지를 행 기준으로 둡니다.",
            wraplength=820,
        ).pack(anchor="w", pady=(6, 0))

        status_text = StringVar(value="파일 선택을 누르면 월별표 목록형 변환 미리보기가 표시됩니다.")
        ttk.Label(frame, textvariable=status_text, foreground="#374151").pack(anchor="w", pady=(10, 0))

        preview_box = ttk.LabelFrame(frame, text="미리보기", padding=8)
        preview_box.pack(fill="both", expand=True, pady=(10, 0))
        preview_box.rowconfigure(0, weight=1)
        preview_box.columnconfigure(0, weight=1)
        preview_text = Text(preview_box, height=14, wrap="none")
        preview_text.grid(row=0, column=0, sticky="nsew")
        preview_scroll_y = ttk.Scrollbar(preview_box, orient="vertical", command=preview_text.yview)
        preview_scroll_y.grid(row=0, column=1, sticky="ns")
        preview_scroll_x = ttk.Scrollbar(preview_box, orient="horizontal", command=preview_text.xview)
        preview_scroll_x.grid(row=1, column=0, sticky="ew")
        preview_text.configure(
            yscrollcommand=preview_scroll_y.set,
            xscrollcommand=preview_scroll_x.set,
            state="disabled",
        )

        def current_id_columns() -> list[str]:
            manual_columns = split_columns(id_columns_text.get())
            if manual_columns:
                return manual_columns
            if table_frame is None:
                return []
            return [column for column in table_frame.columns if column not in detected_value_columns]

        def build_preview_frame() -> pd.DataFrame:
            if table_frame is None:
                return pd.DataFrame([{"안내": "파일 선택을 눌러 월별표 엑셀/CSV 파일을 선택하세요."}])
            engine = HorizontalTableEngine()
            if not detected_value_columns:
                return pd.DataFrame([{"안내": "1월, 2월 같은 월/분기 값 열을 찾지 못했습니다."}])
            id_columns = current_id_columns()
            converted = engine.wide_to_long(table_frame, id_columns=id_columns, value_columns=detected_value_columns)
            return converted.head(10)

        def refresh_preview() -> None:
            try:
                self._write_preview_text(preview_text, build_preview_frame(), limit=10)
            except Exception as exc:
                self._write_preview_text(preview_text, pd.DataFrame([{"미리보기 오류": str(exc)}]), limit=10)

        def choose_file() -> None:
            nonlocal table_frame, detected_value_columns
            selected = filedialog.askopenfilename(
                parent=dialog,
                title="월별표 목록형 변환할 엑셀/CSV 파일을 선택하세요",
                initialdir=self.base_dir,
                filetypes=[("Excel/CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
            )
            if not selected:
                return

            def job(progress):
                progress(10, "원본 파일 미리보기 읽는 중")
                preview_table = load_table(Path(selected), max_rows=PREVIEW_LOAD_ROW_LIMIT)
                progress(55, "월/분기 컬럼 자동 감지 중")
                engine = HorizontalTableEngine()
                detection = engine.detect(preview_table)
                if not detection.value_columns:
                    raise ValueError("1월, 2월 같은 월/분기 값 열을 찾지 못했습니다.")
                auto_id_columns = [column for column in preview_table.columns if column not in detection.value_columns]
                progress(80, "목록형 미리보기 준비 중")
                converted_preview = engine.wide_to_long(
                    preview_table,
                    id_columns=auto_id_columns,
                    value_columns=detection.value_columns,
                ).head(10)
                progress(100, "파일 탑재 미리보기 완료")
                return preview_table, detection.value_columns, converted_preview.head(10)

            def apply_loaded(payload) -> None:
                nonlocal table_frame, detected_value_columns
                table_frame, detected_value_columns, preview = payload
                auto_id_columns = [str(column) for column in table_frame.columns if column not in detected_value_columns]
                file_path.set(selected)
                id_columns_text.set(", ".join(auto_id_columns))
                detected_text = ", ".join(detected_value_columns) if detected_value_columns else "없음"
                status_text.set(f"미리보기 {len(table_frame)}행 기준 / 목록형 값 열 자동 감지: {detected_text}")
                self._write_preview_text(preview_text, preview, limit=10)

            self._run_with_progress("월별표 파일 탑재", job, on_done=apply_loaded, show_success=False)

        def cancel() -> None:
            dialog.destroy()

        def execute() -> None:
            if not file_path.get():
                messagebox.showwarning(APP_TITLE, "먼저 변환할 파일을 선택하세요.")
                return
            selected_file = Path(file_path.get())
            manual_id_columns = split_columns(id_columns_text.get())
            output = self._ask_save_path_or_none(
                "월별표 목록형 변환 결과를 저장할 위치를 선택하세요", "월별표_목록형변환", (selected_file,)
            )
            if not output:
                return
            dialog.destroy()
            notices: list[str] = []

            def job(progress):
                progress(10, "원본 파일 전체 읽는 중")
                full_table = load_table(selected_file, notices=notices)
                engine = HorizontalTableEngine()
                progress(45, "월/분기 컬럼 자동 감지 중")
                detection = engine.detect(full_table)
                if not detection.value_columns:
                    raise ValueError("월/분기처럼 가로로 펼쳐진 값 열을 찾지 못했습니다.")
                id_columns = manual_id_columns or [
                    column for column in full_table.columns if column not in detection.value_columns
                ]
                progress(65, "목록형 표로 변환 중")
                converted = engine.wide_to_long(
                    full_table,
                    id_columns=id_columns,
                    value_columns=detection.value_columns,
                )
                summary = {
                    "workflow": "월별표 목록형 변환",
                    "row_count": len(converted),
                    "auto_value_columns": ", ".join(detection.value_columns),
                }
                result = JobResult(
                    result_frame=converted,
                    summary=summary,
                )
                progress(88, "결과 엑셀 저장 중")
                ReportWriter().write_xlsx(result, output)
                progress(100, "완료")
                return [output]

            self._run_with_progress("월별표 목록형 변환", job, open_path=output.parent, notices=notices)

        ttk.Button(file_row, text="파일 선택", command=choose_file).pack(side="left", padx=(8, 0))

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(18, 0))
        ttk.Button(button_row, text="미리보기 새로고침", command=refresh_preview).pack(side="left")
        ttk.Button(button_row, text="취소", command=cancel).pack(side="right")
        ttk.Button(button_row, text="실행", command=execute).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        refresh_preview()
        self.root.wait_window(dialog)

    def quick_pivot_summary(self) -> None:
        no_column_label = "(선택 안 함)"
        row_count_label = "(행 개수)"

        dialog = Toplevel(self.root)
        dialog.title("피벗 요약표 만들기")
        dialog.geometry("980x820")
        dialog.transient(self.root)
        dialog.grab_set()

        tools = AdminWorkbookTools()
        file_path = StringVar()
        row_column = StringVar()
        column_column = StringVar(value=no_column_label)
        value_column = StringVar(value=row_count_label)
        aggregation = StringVar(value="건수")
        sheet_status = StringVar(value="파일을 선택하면 처리할 시트 목록이 표시됩니다.")
        table_frame: pd.DataFrame | None = None
        table_metadata: dict[str, object] = {}
        available_sheet_names: list[str] = []
        loaded_sheet_names: tuple[str, ...] = ()

        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)
        ttk.Label(
            frame,
            text="파일을 올린 뒤 행 기준, 열 기준, 값 열, 집계 방식을 선택하세요.",
            font=("", 11, "bold"),
        ).pack(anchor="w", pady=(0, 10))

        file_row = ttk.Frame(frame)
        file_row.pack(fill="x", pady=5)
        ttk.Label(file_row, text="원본 파일", width=12).pack(side="left")
        ttk.Entry(file_row, textvariable=file_path).pack(side="left", fill="x", expand=True)

        sheet_box = ttk.LabelFrame(frame, text="처리할 시트 (복수 선택)", padding=8)
        sheet_box.pack(fill="x", pady=(8, 0))
        sheet_list_frame = ttk.Frame(sheet_box)
        sheet_list_frame.pack(side="left", fill="both", expand=True)
        sheet_list = Listbox(sheet_list_frame, height=4, selectmode="extended", exportselection=False)
        sheet_list.pack(side="left", fill="both", expand=True)
        sheet_scrollbar = ttk.Scrollbar(sheet_list_frame, orient="vertical", command=sheet_list.yview)
        sheet_scrollbar.pack(side="right", fill="y")
        sheet_list.configure(yscrollcommand=sheet_scrollbar.set)
        sheet_buttons = ttk.Frame(sheet_box)
        sheet_buttons.pack(side="left", padx=(10, 0), anchor="n")
        ttk.Button(sheet_buttons, text="전체 선택", command=lambda: set_sheet_selection(True)).pack(fill="x")
        ttk.Button(sheet_buttons, text="전체 해제", command=lambda: set_sheet_selection(False)).pack(fill="x", pady=(6, 0))
        ttk.Button(sheet_buttons, text="선택 시트 불러오기", command=lambda: load_selected_sheets()).pack(fill="x", pady=(6, 0))
        ttk.Label(sheet_box, textvariable=sheet_status, foreground="#526173", wraplength=260, justify="left").pack(
            side="left", padx=(10, 0), anchor="n"
        )

        option_box = ttk.LabelFrame(frame, text="요약 기준", padding=10)
        option_box.pack(fill="x", pady=(10, 0))
        for column_index in range(4):
            option_box.columnconfigure(column_index, weight=1)

        ttk.Label(option_box, text="행 기준").grid(row=0, column=0, sticky="w")
        ttk.Label(option_box, text="열 기준").grid(row=0, column=1, sticky="w")
        ttk.Label(option_box, text="값 열").grid(row=0, column=2, sticky="w")
        ttk.Label(option_box, text="집계 방식").grid(row=0, column=3, sticky="w")

        row_combo = ttk.Combobox(option_box, textvariable=row_column, state="readonly")
        column_combo = ttk.Combobox(option_box, textvariable=column_column, state="readonly")
        value_combo = ttk.Combobox(option_box, textvariable=value_column, state="readonly")
        aggregation_combo = ttk.Combobox(
            option_box,
            textvariable=aggregation,
            state="readonly",
            values=["건수", "합계", "평균", "최대", "최소"],
        )
        row_combo.grid(row=1, column=0, sticky="ew", padx=(0, 8), pady=(4, 0))
        column_combo.grid(row=1, column=1, sticky="ew", padx=(0, 8), pady=(4, 0))
        value_combo.grid(row=1, column=2, sticky="ew", padx=(0, 8), pady=(4, 0))
        aggregation_combo.grid(row=1, column=3, sticky="ew", pady=(4, 0))

        ttk.Label(
            frame,
            text="건수는 값 열 없이 행 개수를 셉니다. 합계/평균/최대/최소는 숫자 값 열을 선택하세요.",
            wraplength=780,
        ).pack(anchor="w", pady=(8, 0))

        preview_box = ttk.LabelFrame(frame, text="미리보기", padding=8)
        preview_box.pack(fill="both", expand=True, pady=(10, 0))
        preview_box.rowconfigure(0, weight=1)
        preview_box.columnconfigure(0, weight=1)
        preview_text = Text(preview_box, height=14, wrap="none")
        preview_text.grid(row=0, column=0, sticky="nsew")
        preview_scroll_y = ttk.Scrollbar(preview_box, orient="vertical", command=preview_text.yview)
        preview_scroll_y.grid(row=0, column=1, sticky="ns")
        preview_scroll_x = ttk.Scrollbar(preview_box, orient="horizontal", command=preview_text.xview)
        preview_scroll_x.grid(row=1, column=0, sticky="ew")
        preview_text.configure(
            yscrollcommand=preview_scroll_y.set,
            xscrollcommand=preview_scroll_x.set,
            state="disabled",
        )

        def selected_column_value() -> str | None:
            return None if column_column.get() == no_column_label else column_column.get()

        def selected_value_column() -> str | None:
            if aggregation.get() == "건수" or value_column.get() == row_count_label:
                return None
            return value_column.get()

        def refresh_combos(columns: list[str]) -> None:
            row_combo.configure(values=columns)
            column_combo.configure(values=[no_column_label, *columns])
            value_combo.configure(values=[row_count_label, *columns])

        def selected_sheet_names() -> list[str]:
            return [available_sheet_names[index] for index in sheet_list.curselection()]

        def set_sheet_selection(selected: bool) -> None:
            if selected:
                sheet_list.selection_set(0, END)
            else:
                sheet_list.selection_clear(0, END)
            sheet_status.set(f"{len(selected_sheet_names())}개 선택 — '선택 시트 불러오기'를 눌러 반영하세요.")

        def load_selected_sheets(show_error: bool = True) -> bool:
            nonlocal table_frame, table_metadata, loaded_sheet_names
            selected_names = selected_sheet_names()
            if not file_path.get():
                if show_error:
                    messagebox.showwarning(APP_TITLE, "먼저 요약할 파일을 선택하세요.", parent=dialog)
                return False
            if not selected_names:
                if show_error:
                    messagebox.showwarning(APP_TITLE, "처리할 시트를 하나 이상 선택하세요.", parent=dialog)
                return False
            try:
                table_frame, table_metadata = tools.prepare_pivot_source(
                    file_path.get(),
                    max_rows=PREVIEW_LOAD_ROW_LIMIT,
                    sheet_names=selected_names,
                )
                defaults = tools.infer_pivot_defaults(table_frame)
            except Exception as exc:
                if show_error:
                    messagebox.showerror(APP_TITLE, f"선택한 시트를 읽을 수 없습니다.\n{error_text(exc)}", parent=dialog)
                return False
            columns = [str(column) for column in table_frame.columns]
            loaded_sheet_names = tuple(selected_names)
            refresh_combos(columns)
            row_column.set(defaults["row_column"] if defaults["row_column"] in columns else (columns[0] if columns else ""))
            column_column.set(defaults["column_column"] if defaults["column_column"] in columns else no_column_label)
            value_column.set(defaults["value_column"] if defaults["value_column"] in columns else row_count_label)
            aggregation.set(defaults["aggregation"])
            skipped = tuple(table_metadata.get("skipped_sheet_names", ()))
            skipped_text = f" (빈 시트 {len(skipped)}개 제외)" if skipped else ""
            sheet_status.set(f"{len(table_metadata.get('sheet_names', ()))}개 시트, 미리보기 {len(table_frame)}행 로드{skipped_text}")
            refresh_preview()
            return True

        def build_preview_frame() -> pd.DataFrame:
            if table_frame is None:
                return pd.DataFrame([{"안내": "파일 선택을 눌러 요약할 엑셀/CSV 파일을 선택하세요."}])
            if not row_column.get():
                return pd.DataFrame([{"안내": "행 기준 열을 선택하세요."}])
            result = tools.build_pivot_summary(
                table_frame,
                row_column=row_column.get(),
                column_column=selected_column_value(),
                value_column=selected_value_column(),
                aggregation=aggregation.get(),
                metadata=table_metadata,
            )
            return result.pivot_frame.head(10)

        def refresh_preview() -> None:
            try:
                self._write_preview_text(preview_text, build_preview_frame(), limit=10)
            except Exception as exc:
                self._write_preview_text(preview_text, pd.DataFrame([{"미리보기 오류": str(exc)}]), limit=10)

        def choose_file() -> None:
            nonlocal available_sheet_names, loaded_sheet_names
            selected = filedialog.askopenfilename(
                parent=dialog,
                title="피벗 요약표를 만들 엑셀/CSV 파일을 선택하세요",
                initialdir=self.base_dir,
                filetypes=[("Excel/CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
            )
            if not selected:
                return
            try:
                available_sheet_names = list(tools.list_sheet_names(selected))
            except Exception as exc:
                messagebox.showerror(APP_TITLE, f"파일을 읽을 수 없습니다.\n{error_text(exc)}")
                return
            file_path.set(selected)
            loaded_sheet_names = ()
            sheet_list.delete(0, END)
            for sheet_name in available_sheet_names:
                sheet_list.insert(END, sheet_name)
            if available_sheet_names:
                sheet_list.selection_set(0, END)
            load_selected_sheets()

        def aggregation_changed(_event=None) -> None:
            if aggregation.get() != "건수" and value_column.get() == row_count_label and table_frame is not None:
                default_value = tools.infer_pivot_defaults(table_frame).get("value_column", "")
                if default_value:
                    value_column.set(default_value)
            refresh_preview()

        ttk.Button(file_row, text="파일 선택", command=choose_file).pack(side="left", padx=(8, 0))
        sheet_list.bind(
            "<<ListboxSelect>>",
            lambda _event: sheet_status.set(
                f"{len(selected_sheet_names())}개 선택 — '선택 시트 불러오기'를 눌러 반영하세요."
            ),
        )
        row_combo.bind("<<ComboboxSelected>>", lambda _event: refresh_preview())
        column_combo.bind("<<ComboboxSelected>>", lambda _event: refresh_preview())
        value_combo.bind("<<ComboboxSelected>>", lambda _event: refresh_preview())
        aggregation_combo.bind("<<ComboboxSelected>>", aggregation_changed)

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(18, 0))

        def cancel() -> None:
            dialog.destroy()

        def execute() -> None:
            if not file_path.get() or table_frame is None:
                messagebox.showwarning(APP_TITLE, "먼저 요약할 파일을 선택하세요.")
                return
            if not row_column.get():
                messagebox.showwarning(APP_TITLE, "행 기준 열을 선택하세요.")
                return
            selected_sheets = selected_sheet_names()
            if not selected_sheets:
                messagebox.showwarning(APP_TITLE, "처리할 시트를 하나 이상 선택하세요.")
                return
            if tuple(selected_sheets) != loaded_sheet_names:
                messagebox.showwarning(APP_TITLE, "시트 선택이 변경되었습니다. '선택 시트 불러오기'를 눌러 기준 열을 다시 확인하세요.")
                return
            selected_file = Path(file_path.get())
            selected_row = row_column.get()
            selected_column = selected_column_value()
            selected_value = selected_value_column()
            selected_aggregation = aggregation.get()
            output = self._ask_save_path_or_none(
                "피벗 요약표 결과를 저장할 위치를 선택하세요", "피벗요약표_결과", (selected_file,)
            )
            if not output:
                return
            dialog.destroy()
            notices: list[str] = []

            def job(progress):
                result = tools.write_pivot_workbook(
                    selected_file,
                    output,
                    row_column=selected_row,
                    column_column=selected_column,
                    value_column=selected_value,
                    aggregation=selected_aggregation,
                    progress_callback=progress,
                    sheet_names=selected_sheets,
                )
                notices.extend(pivot_notices(result))
                return [output]

            self._run_with_progress("피벗 요약표 만들기", job, open_path=output.parent, notices=notices)

        ttk.Button(button_row, text="미리보기 새로고침", command=refresh_preview).pack(side="left")
        ttk.Button(button_row, text="취소", command=cancel).pack(side="right")
        ttk.Button(button_row, text="실행", command=execute).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        refresh_preview()
        self.root.wait_window(dialog)

    def quick_organization_order(self) -> None:
        dialog = Toplevel(self.root)
        dialog.title("사용자 지정 순서 정렬")
        dialog.geometry("980x720")
        dialog.transient(self.root)
        dialog.grab_set()

        sorter = OrganizationOrderSorter()
        tools = AdminWorkbookTools()
        file_path = StringVar()
        sort_column = StringVar()
        status_text = StringVar(value="파일을 선택하면 컬럼 목록과 값 순서 목록이 표시됩니다.")
        table_frame: pd.DataFrame | None = None
        table_metadata: dict[str, object] = {}

        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)
        ttk.Label(
            frame,
            text="파일 안의 컬럼을 하나 고른 뒤, 그 컬럼에 들어 있는 값을 원하는 순서로 정렬합니다.",
            font=("", 11, "bold"),
        ).pack(anchor="w", pady=(0, 10))

        file_row = ttk.Frame(frame)
        file_row.pack(fill="x", pady=5)
        ttk.Label(file_row, text="원본 파일", width=12).pack(side="left")
        ttk.Entry(file_row, textvariable=file_path).pack(side="left", fill="x", expand=True)

        option_box = ttk.LabelFrame(frame, text="정렬할 컬럼과 값 순서", padding=10)
        option_box.pack(fill="x", pady=(10, 0))
        option_box.columnconfigure(1, weight=1)
        ttk.Label(option_box, text="컬럼").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        column_combo = ttk.Combobox(option_box, textvariable=sort_column, state="readonly")
        column_combo.grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Label(
            option_box,
            text="컬럼을 고르면 해당 컬럼의 고유값이 아래 목록에 자동으로 뜹니다. 값을 선택하고 위/아래 버튼으로 순서를 바꾸세요.",
            wraplength=820,
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))

        middle = ttk.Frame(frame)
        middle.pack(fill="both", expand=True, pady=(10, 0))
        middle.columnconfigure(0, weight=1)
        middle.columnconfigure(2, weight=2)
        middle.rowconfigure(0, weight=1)

        order_box = ttk.LabelFrame(middle, text="값 순서", padding=8)
        order_box.grid(row=0, column=0, sticky="nsew")
        order_box.rowconfigure(0, weight=1)
        order_box.columnconfigure(0, weight=1)
        order_list = Listbox(order_box, height=16, exportselection=False)
        order_list.grid(row=0, column=0, sticky="nsew")
        order_scroll = ttk.Scrollbar(order_box, orient="vertical", command=order_list.yview)
        order_scroll.grid(row=0, column=1, sticky="ns")
        order_list.configure(yscrollcommand=order_scroll.set)

        move_buttons = ttk.Frame(middle, padding=(8, 0))
        move_buttons.grid(row=0, column=1, sticky="ns")

        preview_box = ttk.LabelFrame(middle, text="미리보기", padding=8)
        preview_box.grid(row=0, column=2, sticky="nsew")
        preview_box.rowconfigure(0, weight=1)
        preview_box.columnconfigure(0, weight=1)
        preview_text = Text(preview_box, height=16, wrap="none")
        preview_text.grid(row=0, column=0, sticky="nsew")
        preview_scroll_y = ttk.Scrollbar(preview_box, orient="vertical", command=preview_text.yview)
        preview_scroll_y.grid(row=0, column=1, sticky="ns")
        preview_scroll_x = ttk.Scrollbar(preview_box, orient="horizontal", command=preview_text.xview)
        preview_scroll_x.grid(row=1, column=0, sticky="ew")
        preview_text.configure(
            yscrollcommand=preview_scroll_y.set,
            xscrollcommand=preview_scroll_x.set,
            state="disabled",
        )

        ttk.Label(frame, textvariable=status_text, foreground="#374151").pack(anchor="w", pady=(10, 0))

        def current_order_values() -> list[str]:
            return [str(order_list.get(index)) for index in range(order_list.size())]

        def set_order_values(values: list[str]) -> None:
            order_list.delete(0, END)
            for value in values:
                order_list.insert(END, value)
            if values:
                order_list.selection_set(0)

        def load_values_from_selected_column() -> None:
            if table_frame is None or not sort_column.get():
                return
            values = sorter.unique_values(table_frame, sort_column.get())
            set_order_values(values)
            status_text.set(f"{sort_column.get()} 컬럼의 고유값 {len(values)}개를 불러왔습니다.")
            refresh_preview()

        def build_preview_frame() -> pd.DataFrame:
            if table_frame is None:
                return pd.DataFrame([{"안내": "파일 선택을 눌러 정렬할 엑셀/CSV 파일을 선택하세요."}])
            if not sort_column.get():
                return pd.DataFrame([{"안내": "정렬할 컬럼을 선택하세요."}])
            order_values = current_order_values()
            if not order_values:
                return pd.DataFrame([{"안내": "선택한 컬럼의 값이 없습니다."}])
            result = sorter.sort_frame(table_frame, sort_column.get(), order_values, metadata=table_metadata)
            return result.result_frame.head(10)

        def refresh_preview() -> None:
            try:
                self._write_preview_text(preview_text, build_preview_frame(), limit=10)
            except Exception as exc:
                self._write_preview_text(preview_text, pd.DataFrame([{"미리보기 오류": str(exc)}]), limit=10)

        def move_selected(offset: int) -> None:
            selected = order_list.curselection()
            if not selected:
                return
            index = int(selected[0])
            new_index = max(0, min(order_list.size() - 1, index + offset))
            if new_index == index:
                return
            value = order_list.get(index)
            order_list.delete(index)
            order_list.insert(new_index, value)
            order_list.selection_clear(0, END)
            order_list.selection_set(new_index)
            order_list.see(new_index)
            refresh_preview()

        def move_to_edge(first: bool) -> None:
            selected = order_list.curselection()
            if not selected:
                return
            index = int(selected[0])
            new_index = 0 if first else order_list.size() - 1
            if new_index == index:
                return
            value = order_list.get(index)
            order_list.delete(index)
            order_list.insert(new_index, value)
            order_list.selection_clear(0, END)
            order_list.selection_set(new_index)
            order_list.see(new_index)
            refresh_preview()

        ttk.Button(move_buttons, text="맨 위", command=lambda: move_to_edge(True), width=8).pack(pady=(0, 6))
        ttk.Button(move_buttons, text="위로", command=lambda: move_selected(-1), width=8).pack(pady=(0, 6))
        ttk.Button(move_buttons, text="아래로", command=lambda: move_selected(1), width=8).pack(pady=(0, 6))
        ttk.Button(move_buttons, text="맨 아래", command=lambda: move_to_edge(False), width=8).pack(pady=(0, 6))

        def choose_file() -> None:
            nonlocal table_frame, table_metadata
            selected = filedialog.askopenfilename(
                parent=dialog,
                title="사용자 지정 순서로 정렬할 엑셀/CSV 파일을 선택하세요",
                initialdir=self.base_dir,
                filetypes=[("Excel/CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
            )
            if not selected:
                return
            try:
                table_frame, table_metadata = tools.load_table(selected)
                columns = [str(column) for column in table_frame.columns]
                column_combo.configure(values=columns)
                sort_column.set(sorter.infer_order_column(table_frame) if columns else "")
                file_path.set(selected)
                load_values_from_selected_column()
            except Exception as exc:
                messagebox.showerror(APP_TITLE, f"파일을 읽을 수 없습니다.\n{error_text(exc)}")

        def column_changed(_event=None) -> None:
            load_values_from_selected_column()

        column_combo.bind("<<ComboboxSelected>>", column_changed)
        ttk.Button(file_row, text="파일 선택", command=choose_file).pack(side="left", padx=(8, 0))

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(18, 0))

        def cancel() -> None:
            dialog.destroy()

        def execute() -> None:
            if not file_path.get():
                messagebox.showwarning(APP_TITLE, "먼저 정렬할 파일을 선택하세요.")
                return
            if not sort_column.get():
                messagebox.showwarning(APP_TITLE, "정렬할 컬럼을 선택하세요.")
                return
            order_values = current_order_values()
            if not order_values:
                messagebox.showwarning(APP_TITLE, "선택한 컬럼에서 정렬할 값을 찾지 못했습니다.")
                return
            selected_file = Path(file_path.get())
            selected_column = sort_column.get()
            output = self._ask_save_path_or_none(
                "사용자 지정 순서 정렬 결과를 저장할 위치를 선택하세요", "사용자지정순서_정렬결과", (selected_file,)
            )
            if not output:
                return
            dialog.destroy()
            notices: list[str] = []

            def job(progress):
                progress(10, "원본 파일 읽는 중")
                full_table, metadata = tools.load_table(selected_file)
                progress(55, "사용자 지정 순서 적용 중")
                result = sorter.sort_frame(full_table, selected_column, order_values, metadata=metadata)
                progress(88, "결과 엑셀 저장 중")
                ReportWriter().write_xlsx(result, output, mark_result_cells=False, include_privacy_scan=False)
                notices.extend(issue.message for issue in result.issues)
                progress(100, "완료")
                return [output]

            self._run_with_progress("사용자 지정 순서 정렬", job, open_path=output.parent, notices=notices)

        ttk.Button(button_row, text="미리보기 새로고침", command=refresh_preview).pack(side="left")
        ttk.Button(button_row, text="취소", command=cancel).pack(side="right")
        ttk.Button(button_row, text="실행", command=execute).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        refresh_preview()
        self.root.wait_window(dialog)

    def quick_lookup(self) -> None:
        reference = self._ask_file_or_none("기준표 파일을 선택하세요")
        if not reference:
            return
        target = self._ask_file_or_none("값을 붙일 대상 파일을 선택하세요")
        if not target:
            return
        output = self._ask_save_path_or_none("값 붙이기 결과를 저장할 위치를 선택하세요", "기준표_값붙이기", (reference, target))
        if not output:
            return

        notices: list[str] = []

        def job(progress):
            progress(10, "기준표 읽는 중")
            reference_frame = load_table(reference, notices=notices)
            progress(25, "대상표 읽는 중")
            target_frame = load_table(target, notices=notices)
            progress(45, "자동 키와 가져올 컬럼 찾는 중")
            plan = AutoLookupPlanner().infer_lookup_plan(reference_frame, target_frame)
            progress(65, "기준표 값 붙이는 중")
            result = MergeEngine().merge_lookup(reference_frame, target_frame, plan.key_spec, list(plan.value_columns))
            attach_auto_summary(result, plan, "기준표에서 값 붙이기")
            progress(88, "결과 엑셀 저장 중")
            ReportWriter().write_xlsx(result, output)
            progress(100, "완료")
            return [output]

        self._run_with_progress("기준표 값 붙이기", job, open_path=output.parent, notices=notices)

    def _build_consolidate_tab(self, notebook: ttk.Notebook) -> None:
        frame = ttk.Frame(notebook, padding=12)
        notebook.add(frame, text="제출자료 수합")
        self.consolidate_folder = StringVar()
        self.consolidate_output = StringVar(value=str(self.output_dir / "제출자료_수합결과.xlsx"))
        self.consolidate_columns = StringVar(value=", ".join(get_template("school_submission_consolidation").standard_columns))
        self._path_row(frame, "수합 폴더", self.consolidate_folder, self.choose_folder)
        self._entry_row(frame, "표준 컬럼", self.consolidate_columns)
        self._path_row(frame, "결과 파일", self.consolidate_output, self.choose_save_file)
        ttk.Button(frame, text="수합 실행", command=self.run_consolidate).pack(anchor="w", pady=10)

    def _build_lookup_tab(self, notebook: ttk.Notebook) -> None:
        frame = ttk.Frame(notebook, padding=12)
        notebook.add(frame, text="값 붙이기")
        self.lookup_reference = StringVar()
        self.lookup_target = StringVar()
        self.lookup_key = StringVar()
        self.lookup_target_key = StringVar()
        self.lookup_values = StringVar()
        self.lookup_output = StringVar(value=str(self.output_dir / "기준표_값붙이기.xlsx"))
        self._path_row(frame, "기준 파일", self.lookup_reference, self.choose_file)
        self._path_row(frame, "대상 파일", self.lookup_target, self.choose_file)
        self._entry_row(frame, "기준 키 컬럼", self.lookup_key)
        self._entry_row(frame, "대상 키 컬럼", self.lookup_target_key)
        self._entry_row(frame, "가져올 컬럼", self.lookup_values)
        self._path_row(frame, "결과 파일", self.lookup_output, self.choose_save_file)
        ttk.Label(frame, text="키/가져올 컬럼을 비워도 컬럼명과 데이터 겹침으로 자동 추천합니다.").pack(anchor="w")
        ttk.Button(frame, text="값 붙이기 실행", command=self.run_lookup).pack(anchor="w", pady=10)

    def _entry_row(self, parent, label: str, variable: StringVar) -> None:
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=4)
        ttk.Label(row, text=label, width=14).pack(side="left")
        ttk.Entry(row, textvariable=variable).pack(side="left", fill="x", expand=True)

    def _path_row(self, parent, label: str, variable: StringVar, chooser) -> None:
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=4)
        ttk.Label(row, text=label, width=14).pack(side="left")
        ttk.Entry(row, textvariable=variable).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text="선택", command=lambda: chooser(variable)).pack(side="left", padx=(6, 0))

    def choose_folder(self, variable: StringVar) -> None:
        selected = filedialog.askdirectory(initialdir=self.base_dir)
        if selected:
            variable.set(selected)

    def choose_file(self, variable: StringVar) -> None:
        selected = filedialog.askopenfilename(
            initialdir=self.base_dir,
            filetypes=[("Excel/CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
        )
        if selected:
            variable.set(selected)

    def choose_save_file(self, variable: StringVar) -> None:
        selected = filedialog.asksaveasfilename(
            initialdir=self.output_dir,
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if selected:
            variable.set(selected if selected.lower().endswith(".xlsx") else f"{selected}.xlsx")

    def run_consolidate(self) -> None:
        folder = self.consolidate_folder.get()
        standard_columns = split_columns(self.consolidate_columns.get()) or None
        output = Path(self.consolidate_output.get())

        def job(progress):
            progress(5, "수합 폴더 파일 읽는 중")
            result = ConsolidationEngine().consolidate_folder(
                folder,
                standard_columns=standard_columns,
                template="school_submission_consolidation",
                progress_callback=progress,
            )
            progress(88, "결과 엑셀 저장 중")
            ReportWriter().write_xlsx(result, output, mark_result_cells=False, include_privacy_scan=False)
            progress(100, "완료")
            return [output]

        self._run_with_progress("제출자료 수합", job, open_path=output.parent)

    def run_lookup(self) -> None:
        reference_path = Path(self.lookup_reference.get())
        target_path = Path(self.lookup_target.get())
        preferred_key = tuple(split_columns(self.lookup_key.get()))
        preferred_target_key = tuple(split_columns(self.lookup_target_key.get()))
        preferred_values = tuple(split_columns(self.lookup_values.get()))
        output = Path(self.lookup_output.get())

        def job(progress):
            progress(10, "기준표 읽는 중")
            reference = load_table(reference_path)
            progress(25, "대상표 읽는 중")
            target = load_table(target_path)
            progress(45, "자동 키와 가져올 컬럼 찾는 중")
            plan = AutoLookupPlanner().infer_lookup_plan(
                reference,
                target,
                preferred_reference_key_columns=preferred_key,
                preferred_target_key_columns=preferred_target_key,
                preferred_value_columns=preferred_values,
            )
            progress(65, "기준표 값 붙이는 중")
            result = MergeEngine().merge_lookup(reference, target, plan.key_spec, list(plan.value_columns))
            attach_auto_summary(result, plan, "기준표에서 값 붙이기")
            progress(88, "결과 엑셀 저장 중")
            ReportWriter().write_xlsx(result, output)
            progress(100, "완료")
            return [output]

        self._run_with_progress("값 붙이기", job, open_path=output.parent)

    def _run(self, label: str, job, open_path: Path | None = None) -> None:
        try:
            self.status.set(f"{label} 실행 중...")
            self.root.update_idletasks()
            outputs = job()
            self.log_insert(f"[완료] {label}")
            for output in outputs:
                self.log_insert(f"  - {output}")
            if outputs:
                self.last_output_dir = Path(outputs[0]).parent
            self.status.set(f"{label} 완료")
            if open_path:
                self.open_folder(open_path)
            messagebox.showinfo(APP_TITLE, f"{label} 작업을 마쳤습니다.")
        except Exception as exc:
            self.status.set(f"{label} 실패")
            self.log_insert(f"[실패] {label}: {exc}")
            self.log_insert(traceback.format_exc())
            messagebox.showerror(APP_TITLE, error_text(exc))

    def _run_with_progress(
        self,
        label: str,
        job,
        open_path: Path | None = None,
        on_done=None,
        show_success: bool = True,
        wait: bool = False,
        notices: list[str] | None = None,
    ) -> None:
        dialog = Toplevel(self.root)
        dialog.title(f"{label} 진행률")
        dialog.geometry("460x170")
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.resizable(False, False)

        stage_var = StringVar(value="작업 준비 중")
        percent_var = StringVar(value="0%")
        frame = ttk.Frame(dialog, padding=18)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=label, font=("", 11, "bold")).pack(anchor="w")
        ttk.Label(frame, textvariable=stage_var, foreground="#374151").pack(anchor="w", pady=(10, 6))

        progress_bar = ttk.Progressbar(frame, maximum=100, mode="determinate")
        progress_bar.pack(fill="x")
        ttk.Label(frame, textvariable=percent_var).pack(anchor="e", pady=(4, 0))

        events = queue.Queue()
        finished = {"value": False}
        cancel_requested = threading.Event()
        save_started = threading.Event()

        def request_cancel() -> None:
            if save_started.is_set():
                stage_var.set("결과를 저장하는 중입니다. 저장이 끝나면 완료됩니다.")
                return
            cancel_requested.set()
            stage_var.set("취소 요청을 처리하는 중입니다.")
            cancel_button.configure(state="disabled")

        def report_progress(percent: int, message: str) -> None:
            if cancel_requested.is_set():
                raise JobCancelled("사용자가 작업을 취소했습니다.")
            if "저장" in message or "서식 적용" in message or percent >= 100:
                save_started.set()
            else:
                save_started.clear()
            events.put(("progress", max(0, min(int(percent), 100)), str(message)))

        def worker() -> None:
            try:
                outputs = job(report_progress)
                events.put(("cancelled",) if cancel_requested.is_set() and not save_started.is_set() else ("done", outputs))
            except JobCancelled:
                events.put(("cancelled",))
            except Exception as exc:
                events.put(("error", exc, traceback.format_exc()))

        def close_dialog() -> None:
            try:
                dialog.grab_release()
            except Exception:
                pass
            dialog.destroy()

        def handle_done(result) -> None:
            finished["value"] = True
            if on_done is not None:
                close_dialog()
                try:
                    on_done(result)
                    self.status.set(f"{label} 완료")
                except Exception as exc:
                    self.status.set(f"{label} 실패")
                    self.log_insert(f"[실패] {label}: {exc}")
                    self.log_insert(traceback.format_exc())
                    messagebox.showerror(APP_TITLE, error_text(exc))
                return

            outputs = result or []
            self.log_insert(f"[완료] {label}")
            for output in outputs:
                self.log_insert(f"  - {output}")
            if outputs:
                self.last_output_dir = Path(outputs[0]).parent
            self.status.set(f"{label} 완료")
            close_dialog()
            if open_path:
                self.open_folder(open_path)
            for notice in notices or []:
                self.log_insert(notice)
            if notices:
                messagebox.showwarning(APP_TITLE, "\n".join([f"{label} 작업을 마쳤지만 확인할 것이 있습니다.", "", *notices]))
            elif show_success:
                messagebox.showinfo(APP_TITLE, f"{label} 작업을 마쳤습니다.")

        def handle_error(exc, formatted_traceback: str) -> None:
            finished["value"] = True
            self.status.set(f"{label} 실패")
            self.log_insert(f"[실패] {label}: {exc}")
            self.log_insert(formatted_traceback)
            close_dialog()
            messagebox.showerror(APP_TITLE, error_text(exc))

        def poll_events() -> None:
            try:
                while True:
                    event = events.get_nowait()
                    event_type = event[0]
                    if event_type == "progress":
                        percent = int(event[1])
                        message = str(event[2])
                        progress_bar["value"] = percent
                        stage_var.set(message)
                        percent_var.set(f"{percent}%")
                        self.status.set(f"{label} {percent}% - {message}")
                        cancel_button.configure(state="disabled" if save_started.is_set() or cancel_requested.is_set() else "normal")
                    elif event_type == "done":
                        handle_done(event[1])
                        return
                    elif event_type == "error":
                        handle_error(event[1], str(event[2]))
                        return
                    elif event_type == "cancelled":
                        finished["value"] = True
                        self.status.set(f"{label} 취소")
                        self.log_insert(f"[취소] {label}")
                        close_dialog()
                        return
            except queue.Empty:
                pass
            if not finished["value"]:
                self.root.after(100, poll_events)

        cancel_button = ttk.Button(frame, text="작업 취소", command=request_cancel)
        cancel_button.pack(anchor="e", pady=(4, 0))
        dialog.protocol("WM_DELETE_WINDOW", request_cancel)
        self.status.set(f"{label} 실행 중...")
        threading.Thread(target=worker, daemon=True).start()
        poll_events()
        if wait:
            try:
                if dialog.winfo_exists():
                    self.root.wait_window(dialog)
            except Exception:
                pass

    def log_insert(self, text: str) -> None:
        self.log.insert(END, text + "\n")
        self.log.see(END)

    def open_folder(self, path: Path) -> None:
        path.mkdir(parents=True, exist_ok=True)
        os.startfile(path)


def main() -> int:
    if "--smoke" in sys.argv:
        samples = resource_path("samples/public_admin")
        if not samples.exists():
            raise SystemExit(f"sample data missing: {samples}")
        return 0
    root = Tk()
    LocalApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
