"""README의 성능 표를 다시 잰다. 자료는 모두 실행할 때 지어낸다.

    python scripts/benchmark.py                 # 이 작업본
    python scripts/benchmark.py --src 다른폴더/src  # 다른 판의 소스를 같은 문항으로
"""
from __future__ import annotations

import argparse
import random
import statistics
import sys
import tempfile
import time
from pathlib import Path

parser = argparse.ArgumentParser()
parser.add_argument("--src", default=str(Path(__file__).resolve().parents[1] / "src"))
parser.add_argument("--repeat", type=int, default=5)
ARGS = parser.parse_args()
sys.path.insert(0, ARGS.src)

import pandas as pd  # noqa: E402

from vhlookup_core.admin_tools import AdminWorkbookTools  # noqa: E402
from vhlookup_core.consolidation import ConsolidationEngine  # noqa: E402
from vhlookup_core.keys import KeyRecommender  # noqa: E402
from vhlookup_core.workbook_diff import WorkbookDiffEngine  # noqa: E402


def people(ids, **extra):
    return pd.DataFrame({"사번": [f"{i:06d}" for i in ids], "부서": [f"부서{i % 30}" for i in ids], **extra})


def right_keys() -> str:
    """1,000행이 넘는 두 명단에서 자동 기준열이 사번으로 잡히는지. 줄 순서, 행 수, 표기를 바꿔 본다."""
    right = total = 0
    for count in (1200, 3000, 8000):
        for order in ("같은 순서", "거꾸로", "섞음", "부서순"):
            for part in (1.0, 0.6, 0.1):
                for kind in ("그대로", "앞자리 0 빠짐", "두 달치", "열 이름 다름"):
                    ids = random.Random(f"{count}{order}{part}{kind}").sample(range(count), int(count * part))
                    key = {"같은 순서": lambda i: i, "거꾸로": lambda i: -i, "부서순": lambda i: (i % 30, i)}.get(order)
                    ids = sorted(ids, key=key) if key else ids
                    pay = people(ids, 급여=[1000 + i for i in ids])
                    if kind == "앞자리 0 빠짐":
                        pay["사번"] = [str(i) for i in ids]
                    if kind == "두 달치":
                        pay = pd.concat([pay.assign(월=month) for month in (1, 2)], ignore_index=True)
                    if kind == "열 이름 다름":
                        pay = pay.rename(columns={"사번": "직원 코드"})
                    found = KeyRecommender().recommend(people(range(count), 이름=[f"직원{i}" for i in range(count)]), pay, limit=1)
                    total += 1
                    right += bool(found) and "사번" in found[0].reference_columns
    return f"{right}/{total}"


def kept_values(folder: Path) -> str:
    """양쪽에 다 있는 '부서' 값이 다른 사람마다 둘째 파일의 값이 결과에 남는지."""
    kept = total = 0
    for seed in range(40):
        rng = random.Random(seed)
        ids = list(range(rng.randint(5, 40)))
        first, second = people(ids, 성명=[f"가상{i}" for i in ids]), people(ids, 급여=[1000 + i for i in ids])
        moved = rng.sample(ids, max(1, len(ids) // 5))
        second.loc[moved, "부서"] = [f"옮긴부서{i}" for i in moved]
        first.to_excel(folder / "명단.xlsx", index=False)
        second.sample(frac=1, random_state=seed).to_excel(folder / "급여.xlsx", index=False)
        result = ConsolidationEngine().merge_files_by_columns([folder / "명단.xlsx", folder / "급여.xlsx"]).result_frame
        values = set(result.astype(str).to_numpy().ravel())
        total += len(moved)
        kept += sum(f"옮긴부서{i}" in values for i in moved)
    return f"{kept}/{total}"


def pay_of_others(folder: Path) -> str:
    """한쪽 파일의 사번에서만 앞자리 0이 빠졌을 때 남의 급여가 붙거나 제 급여를 못 붙인 사람. 이름이 같은 사람이 섞여 있다."""
    wrong = missing = total = 0
    for seed in range(60):
        rng = random.Random(seed)
        numbers = rng.sample(range(1000, 99999), rng.choice([20, 60, 150]) + 3)
        names = {i: rng.choice("김이박최정강조윤장임한오서신권황안송류홍") + rng.choice(["가온", "나래", "다솜", "라온", "마루", "바다", "사랑", "아라"]) for i in numbers}
        roster, joined = numbers[:-3], numbers[-3:]
        unpaid = set(rng.sample(roster, len(roster) // 15 + 1))
        paid = [i for i in roster if i not in unpaid] + joined
        rng.shuffle(paid)
        shapes = [lambda i: f"{i:06d}", int]
        ours, theirs = shapes if seed % 2 else shapes[::-1]
        pd.DataFrame({"사번": map(ours, roster), "성명": [names[i] for i in roster]}).to_excel(folder / "명단0.xlsx", index=False)
        pd.DataFrame({"사번": map(theirs, paid), "성명": [names[i] for i in paid], "급여": paid}).to_excel(folder / "급여0.xlsx", index=False)
        found = ConsolidationEngine().merge_files_by_columns([folder / "명단0.xlsx", folder / "급여0.xlsx"]).result_frame["급여"].tolist()
        for i, value in zip(roster, found):
            total += 1
            wrong += pd.notna(value) and value != i
            missing += pd.isna(value) and i not in unpaid
    return f"남의 급여 {wrong}명, 못 붙임 {missing}명 / {total}명"


def pivot_total(folder: Path) -> str:
    """원본에 '합계' 줄이 있는 시트 두 장의 피벗 총합계. 바른 값은 600이다."""
    book = folder / "합계 줄.xlsx"
    with pd.ExcelWriter(book) as writer:
        for month in ("1월", "2월"):
            pd.DataFrame([["총무과", 100], ["인사과", 200], ["합계", 300]], columns=["부서", "금액"]).to_excel(writer, sheet_name=month, index=False)
    AdminWorkbookTools().write_pivot_workbook(book, folder / "피벗.xlsx", row_column="부서", value_column="금액", aggregation="합계")
    return str(pd.read_excel(folder / "피벗.xlsx", sheet_name="피벗요약").iloc[-1, -1])


def seconds(run) -> str:
    times = []
    for _ in range(ARGS.repeat):
        start = time.perf_counter()
        run()
        times.append(time.perf_counter() - start)
    return f"{statistics.median(times):.2f}초 ({min(times):.2f}~{max(times):.2f})"


def main() -> None:
    with tempfile.TemporaryDirectory() as name:
        folder = Path(name)
        ids = list(range(5000))
        people(ids, 성명=[f"가상{i}" for i in ids]).to_excel(folder / "a.xlsx", index=False)
        people(ids, 급여=ids).to_excel(folder / "b.xlsx", index=False)
        people(ids, 급여=[i + (i % 50 == 0) for i in ids]).to_excel(folder / "c.xlsx", index=False)
        print(f"pandas {pd.__version__}, Python {sys.version.split()[0]}")
        print("큰 명단에서 사번을 기준열로 고름:", right_keys())
        print("값이 다른 칸에서 둘째 파일 값이 남음:", kept_values(folder))
        print("사번의 앞자리 0이 한쪽에서만 빠진 명단:", pay_of_others(folder))
        print("합계 줄이 있는 자료의 피벗 총합계(바른 값 600):", pivot_total(folder))
        print("열 합치기 5,000행 두 파일:", seconds(lambda: ConsolidationEngine().merge_files_by_columns([folder / "a.xlsx", folder / "b.xlsx"])))
        print("전/후 비교 5,000행 두 파일:", seconds(lambda: WorkbookDiffEngine().compare_files(folder / "b.xlsx", folder / "c.xlsx")))


if __name__ == "__main__":
    main()
