"""Measure the desktop workflows on the bundled 10,000-row samples."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from statistics import median
from tempfile import TemporaryDirectory
from time import perf_counter

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
if __name__ == "__main__":
    sys.path.insert(0, str(ROOT / "src"))

from vhlookup_core import (  # noqa: E402
    AdminWorkbookTools,
    ConsolidationEngine,
    HorizontalTableEngine,
    JobResult,
    ReportWriter,
    WorkbookDiffEngine,
    WorkbookDiffReportWriter,
)
from vhlookup_core.loader import PreviewLoader  # noqa: E402

SAMPLES = ROOT / "samples" / "public_admin"
MERGE = SAMPLES / "03_merge_files" / "large_column_merge_10k"
FILES = [MERGE / "large_employee_master_10k.xlsx", MERGE / "large_training_results_10k.xlsx"]
DIFF = SAMPLES / "04_before_after_validation" / "large_before_after_diagonal_10k"


def check_report(path: Path, sheet: str, shape: tuple[int, int]) -> None:
    book = load_workbook(path, read_only=True)
    try:
        assert book.sheetnames == [sheet, "확인사항"]
        assert (book[sheet].max_row, book[sheet].max_column) == (shape[0] + 1, shape[1])
    finally:
        book.close()


def run(folder: Path) -> dict[str, float]:
    start = perf_counter()
    preview = ConsolidationEngine(loader=PreviewLoader())
    mode = preview.recommend_merge_mode(FILES, max_rows_per_file=250)
    sample = preview.merge_files_by_columns(FILES, max_rows_per_file=250)
    assert mode == "columns" and sample.result_frame.shape == (249, 141)
    elapsed = perf_counter() - start
    totals = {"자동 방향 추천 및 미리보기": elapsed}
    print(f"자동 방향 추천 및 미리보기  {elapsed:.2f}초", flush=True)

    for job in ("열 합치기", "전후 비교", "월별표 변환"):
        path = folder / f"{job}.xlsx"
        start = perf_counter()
        if job == "열 합치기":
            result = ConsolidationEngine().merge_files_by_columns(FILES)
            assert result.result_frame.shape == (10_000, 141) and not result.issues
            ready = perf_counter()
            ReportWriter().write_xlsx(result, path, include_privacy_scan=False)
            sheet, shape = "결과", result.result_frame.shape
        elif job == "전후 비교":
            diff = WorkbookDiffEngine().compare_files(
                DIFF / "before_10k_50cols.csv", DIFF / "after_diagonal_changes_10k_50cols.csv"
            )
            assert diff.summary["matched_key_count"] == 10_000
            assert diff.summary["changed_cell_count"] == len(diff.comments) == 49
            ready = perf_counter()
            WorkbookDiffReportWriter().write_xlsx(diff, path)
            sheet, shape = "후파일_메모", diff.after_frame.shape
        else:
            frame, _ = AdminWorkbookTools().load_table(SAMPLES / "05_horizontal_table" / "large_monthly_budget_wide_10k.csv")
            engine = HorizontalTableEngine()
            months = engine.detect(frame).value_columns
            converted = engine.wide_to_long(frame, [c for c in frame if c not in months], months)
            assert converted.shape == (120_000, 7)
            result = JobResult(converted, summary={
                "workflow": "월별표 목록형 변환", "row_count": len(converted), "auto_value_columns": ", ".join(months),
            })
            ready = perf_counter()
            ReportWriter().write_xlsx(result, path)
            sheet, shape = "결과", converted.shape
        end = perf_counter()
        check_report(path, sheet, shape)
        totals[job] = end - start
        print(f"{job}  읽기·처리 {ready - start:.2f}초  저장 {end - ready:.2f}초  합계 {end - start:.2f}초", flush=True)
    return totals


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--repeat", type=int, default=1, help="반복 측정 횟수")
    args = parser.parse_args()
    if args.repeat < 1:
        parser.error("반복 횟수는 1 이상이어야 합니다.")
    print(f"측정 모듈  {sys.modules[ReportWriter.__module__].__file__}", flush=True)
    results = []
    for i in range(args.repeat):
        if args.repeat > 1:
            print(f"\n{i + 1}/{args.repeat}회", flush=True)
        with TemporaryDirectory(prefix="vhlookup-benchmark-") as temp:
            results.append(run(Path(temp)))
    if args.repeat > 1:
        print(f"\n{args.repeat}회 전체 소요 시간 중앙값")
        for job in results[0]:
            print(f"{job}  {median(r[job] for r in results):.2f}초")


if __name__ == "__main__":
    main()
