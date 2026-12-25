# VHLookup Local

여러 사람이 낸 엑셀과 CSV를 합치고, 대조하고, 바뀐 곳을 찾아 주는 윈도우용 프로그램입니다. 내 PC에서만 돌고 원본 파일은 고치지 않습니다.

![VHLookup Local 첫 화면. 개인정보 마스킹부터 여러 시트 합치기까지 버튼 여덟 개가 있다](docs/assets/vhlookup-local-main.jpg)

[프로그램 내려받기(zip)](https://github.com/koul777/VHLookup/releases/latest/download/VHLookupLocal_v1.4.zip) · [메뉴 여덟 개 이어보기 영상](docs/videos/VHLookup_menu_walkthrough.mp4) · [소개 영상](docs/videos/VHLookup_brand_trailer.mp4) · [사용설명서 PDF](https://raw.githubusercontent.com/koul777/VHLookup/main/docs/manuals/VHLookup_User_Guide.pdf)

## 업데이트 내역

### 2026-12-25

- 원본에 `합계` 줄이 있으면 피벗 총합계가 두 배로 나오던 문제를 고쳤습니다.
- 열 합치기에서 이름이 같은 열의 값이 파일마다 다르면 둘 다 남기고, 어느 행이 다른지 `확인사항`에 적습니다. 전에는 첫 파일 값만 남고 알림이 없었습니다.
- 큰 명단에서 사번 대신 부서를 기준열로 고르던 문제를 고쳤습니다. 시험한 144번 가운데 사번을 고른 것이 49번에서 144번으로 늘었습니다.
- 기준값이 겹치거나, 공백과 하이픈만 다르거나, 앞자리 0이 다르면 알립니다.

**이 변경은 소스에만 있습니다.** 내려받는 `VHLookupLocal_v1.4.zip`에는 아직 들어 있지 않습니다. 그 전 내역은 [변경 내역](docs/CHANGELOG.md)에 있습니다.

## 누가 언제 쓰나

공공기관, 교육청, 학교에서 인사, 총무, 예산 일을 하는 사람이 다음과 같은 때 씁니다.

- 부서나 학교가 따로 낸 파일을 하나로 모을 때
- 직원 명단에 급여나 교육이수 자료를 사번으로 붙일 때
- 고치기 전과 뒤의 파일에서 바뀐 칸, 새로 생긴 행, 사라진 행을 찾을 때
- 명단을 밖으로 보내기 전에 이름, 주민등록번호, 연락처를 가릴 때

파이썬이나 엑셀 함수를 몰라도 됩니다.

## 3분 안에 켜 보기

### 윈도우에서 프로그램으로

1. [VHLookupLocal_v1.4.zip](https://github.com/koul777/VHLookup/releases/latest/download/VHLookupLocal_v1.4.zip)을 내려받아 압축을 풉니다.
2. `VHLookupLocal_v1.4.exe`를 더블클릭합니다.
3. 할 일 버튼을 누르고, 파일을 올리고, 미리보기를 확인한 뒤 `실행`을 누릅니다.

서명하지 않은 실행파일이라 윈도우가 경고할 수 있습니다. 파일이 맞는지 확인하는 SHA256 값과 푸는 방법은 [사용 안내](docs/USER_GUIDE.md#다운로드가-차단될-때)에 있습니다.

지금 내려받는 v1.4는 2026-08-24에 만든 파일입니다. 아래 성능 표의 수정은 아직 들어 있지 않고 소스에만 있습니다.

### 소스로

파이썬 3.10 이상이 필요합니다. 저장소를 내려받은 폴더에서 실행합니다.

```bash
python -m pip install -e .
python scripts/run_public_admin_demo.py
```

`demo_output` 폴더에 샘플을 처리한 결과 엑셀 아홉 개가 생깁니다. 윈도우에서는 `run_app.bat`으로 화면을 켭니다.

## 할 수 있는 일

| 메뉴 | 하는 일 |
| --- | --- |
| 1. 개인정보 마스킹 | 이름, 주민등록번호, 연락처, 계좌번호 같은 열을 찾아 글자 수만큼 `*`로 가림 |
| 2. 분류별 시트 나누기 | 부서나 기관 열을 기준으로 시트를 나눔 |
| 3. 파일 여러 개 합치기 | 같은 양식은 아래로 잇고, 다른 자료는 사번 같은 기준열로 옆에 붙임 |
| 4. 전/후 파일 검증 | 바뀐 칸, 새 행, 사라진 행을 색과 메모로 표시 |
| 5. 월별표 목록형 변환 | 1월, 2월로 옆에 펼친 표를 목록으로 바꿈 |
| 6. 피벗 요약표 | 부서별, 월별 건수와 합계를 냄 |
| 7. 사용자 지정 순서 정렬 | 직제순처럼 정한 순서로 행을 정렬 |
| 8. 여러 시트 합치기 | 한 파일의 시트들을 하나로 이음 |

### 예: 직원 명단에 급여 붙이기

`명단.xlsx`

| 사번 | 성명 | 부서 |
| --- | --- | --- |
| 001 | 가상일 | 총무과 |
| 002 | 가상이 | 인사과 |
| 003 | 가상삼 | 감사실 |

`급여.xlsx`

| 사번 | 부서 | 급여 |
| --- | --- | --- |
| 001 | 총무과 | 3100000 |
| 002 | 재무과 | 2900000 |
| 004 | 감사실 | 2700000 |

결과 파일의 `결과` 시트

| 사번 | 성명 | 부서 | 부서_급여 | 급여 |
| --- | --- | --- | --- | --- |
| 001 | 가상일 | 총무과 | 총무과 | 3100000 |
| 002 | 가상이 | 인사과 | 재무과 | 2900000 |
| 003 | 가상삼 | 감사실 | | |
| 004 | | 감사실 | 감사실 | 2700000 |

`확인사항` 시트에는 사람이 볼 것을 행 번호와 함께 적습니다.

- 두 파일의 값이 다름: 명단.xlsx 3행은 '인사과', 급여.xlsx 3행은 '재무과'
- 짝이 없음: 명단.xlsx 4행(003)은 급여.xlsx에 없음
- 한쪽 파일에만 있는 행: 급여.xlsx 4행(004)

메뉴마다 쓰는 법, 전후 그림, 짧은 영상, 연습용 샘플은 [사용 안내](docs/USER_GUIDE.md)에 있습니다.

### 명령줄로 쓰기

샘플 자료로 바로 돌려 볼 수 있습니다. 화면에 있는 기능 가운데 일부만 됩니다.

```bash
python -m vhlookup_cli.main inspect --path samples/public_admin/03_merge_files/row_merge_messy_headers --out inspect.xlsx
python -m vhlookup_cli.main consolidate --folder samples/public_admin/03_merge_files/row_merge_school_submissions --out merged.xlsx
python -m vhlookup_cli.main lookup --reference samples/public_admin/03_merge_files/column_merge_hr_training/hr_employee_master.csv --target samples/public_admin/03_merge_files/column_merge_hr_training/hr_training_completion.csv --out lookup.xlsx
python -m vhlookup_cli.main horizontal --file samples/public_admin/05_horizontal_table/monthly_budget_wide.csv --out monthly_list.xlsx
```

## 잰 성능

2026-12-25에 맥스튜디오(M5 Max), 파이썬 3.12.16, pandas 3.1.2에서 쟀습니다. 고치기 전은 커밋 `ed9c795`입니다. 자료는 모두 지어낸 명단입니다.

| 항목 | 고치기 전 | 지금 |
| --- | --- | --- |
| 1,200~8,000명 명단에서 사번을 기준열로 고름 | 49/144 | 144/144 |
| 두 파일의 부서가 다를 때 둘째 파일 값이 결과에 남음 | 0/159 | 159/159 |
| 합계 줄이 있는 자료의 피벗 총합계(바른 값 600) | 1,200 | 600 |
| 열 합치기, 5,000행 두 파일 | 0.47초, 0.56초 | 0.51초, 0.59초 |
| 전/후 비교, 5,000행 두 파일 | 0.30초, 0.41초 | 0.39초, 0.38초 |

시간은 번갈아 두 번씩 잰 중앙값(다섯 번)입니다. 다른 작업이 함께 돌던 기계라 흔들림이 커서, 빨라지거나 느려졌다고 말할 만한 차이는 아닙니다.

```bash
python scripts/benchmark.py
```

## 자료와 개인정보

- 파일을 서버나 클라우드로 보내지 않습니다. 결과는 저장 창에서 고른 자리에만 생깁니다.
- 원본 파일은 읽기만 합니다.
- 가리기는 `1. 개인정보 마스킹`에서만 합니다. 다른 메뉴의 결과에는 이름과 연락처가 원본 그대로 들어갑니다.
- `마스킹내역` 시트에는 원본 값 없이 위치와 종류만 적습니다.

보안 담당자에게 보여 줄 설명은 [보안 검토 설명](docs/security_review_brief.md)에 있습니다.

## 알려진 한계

- 기준열을 자동으로 고르지만 틀릴 수 있습니다. 결과를 쓰기 전에 `확인사항` 시트를 보고, 틀리면 `컬럼 매칭 수정`에서 직접 고르세요.
- 한쪽 파일에서만 사번의 앞자리 0이 빠지면 성명을 기준열로 골라, 이름이 같은 다른 사람의 급여가 붙을 수 있습니다. 두 파일에 사번이 있는데 기준열이 성명이면 `컬럼 매칭 수정`에서 사번을 고르세요. 열 이름이 `사번`과 `직원번호`처럼 다르면 사번이 다르다는 알림이 나오지 않습니다.
- 개인정보 열은 열 이름과 값의 모양으로 찾습니다. 못 찾는 열이 있을 수 있으니 체크박스를 확인하세요.
- `사번`의 공백이나 하이픈만 다른 값은 같은 사람으로 맞추지 않고 알리기만 합니다.
- 명령줄 `inspect` 결과에는 `column_schema_mismatch`처럼 영어 이름이 그대로 남은 곳이 있습니다.
- 실행파일과 `.bat` 파일은 윈도우에서만 씁니다.

## 시험 돌리기

```bash
python -m pip install -e ".[dev]"
python -m pytest -o addopts=
```

2026-12-25에 pandas 2.2.2와 3.1.2에서 각각 290개가 모두 통과했습니다. `-o addopts=`는 윈도우 임시 폴더로 정해 둔 설정을 끄는 옵션이라 맥과 리눅스에서 필요합니다.

실행파일은 윈도우에서 `build_exe.bat`으로 만듭니다. 결과는 `dist\VHLookupLocal_v1.4.exe`입니다.

## 더 볼 것

- [사용 안내](docs/USER_GUIDE.md): 메뉴별 설명, 영상, 샘플, 색상 기준
- [변경 내역](docs/CHANGELOG.md), [2026-07-04 상세 변경](docs/update_notes_2026-07-04.md)
- [실행안내.md](실행안내.md): 비개발자용 실행 순서
- [샘플 데이터 카탈로그](docs/sample_catalog.md)

코드는 `src/vhlookup_core`(처리), `src/vhlookup_app`(화면), `src/vhlookup_cli`(명령줄)로 나뉩니다.

## 라이선스

아직 정하지 않았습니다.
