from zipfile import ZipFile

import pandas as pd
from openpyxl import load_workbook

from vhlookup_core.privacy_masking import PrivacyMaskingEngine, SHEET_MASKED, SHEET_RECORDS


def test_privacy_masking_masks_common_personal_information(tmp_path):
    source = tmp_path / "privacy.xlsx"
    output = tmp_path / "masked.xlsx"
    remark = "주민번호 8505052234567 확인 생년월일 1900/01/01 93년8월11일생 생년 930811"
    pd.DataFrame(
        {
            "성명": ["홍길동"],
            "주민등록번호": ["900101-1234567"],
            "외국인등록번호": ["880811-5234567"],
            "연락처": ["010-1234-5678"],
            "이메일": ["hong@example.go.kr"],
            "계좌번호": ["110123456789"],
            "주소": ["서울특별시 중구 세종대로 110"],
            "성별": ["남"],
            "나이": [38],
            "생년월일": ["1988-08-11"],
            "비고": [remark],
        }
    ).to_excel(source, index=False)

    PrivacyMaskingEngine().write_xlsx(source, output)

    sheets = pd.read_excel(output, sheet_name=None)
    workbook = load_workbook(output)
    masked = sheets[SHEET_MASKED]
    records = sheets[SHEET_RECORDS]

    assert workbook.sheetnames[0] == SHEET_MASKED
    assert masked.loc[0, "성명"] == "*" * len("홍길동")
    assert masked.loc[0, "주민등록번호"] == "*" * len("900101-1234567")
    assert masked.loc[0, "외국인등록번호"] == "*" * len("880811-5234567")
    assert masked.loc[0, "연락처"] == "*" * len("010-1234-5678")
    assert masked.loc[0, "이메일"] == "*" * len("hong@example.go.kr")
    assert masked.loc[0, "계좌번호"] == "*" * len("110123456789")
    assert masked.loc[0, "주소"] == "*" * len("서울특별시 중구 세종대로 110")
    assert masked.loc[0, "성별"] == "*"
    assert masked.loc[0, "나이"] == "**"
    assert masked.loc[0, "생년월일"] == "*" * len("1988-08-11")
    assert masked.loc[0, "비고"] == "*" * len(remark)
    assert set(records["마스킹 유형"]) >= {
        "이름",
        "주민등록번호",
        "연락처",
        "이메일",
        "계좌번호",
        "주소",
        "성별",
        "나이",
        "생년월일",
    }
    assert "홍길동" not in records.to_string()
    assert "1234567" not in records.to_string()
    assert "880811" not in masked.to_string()
    assert "010" not in masked.to_string()
    assert "5678" not in masked.to_string()
    assert "110123456789" not in masked.to_string()
    assert "1988-08-11" not in masked.to_string()
    assert "1900/01/01" not in masked.to_string()
    assert "93년8월11일" not in masked.to_string()
    assert "930811" not in masked.to_string()
    assert workbook[SHEET_MASKED]["A2"].comment is not None

    with ZipFile(output) as archive:
        drawing_xml = "\n".join(
            archive.read(name).decode("utf-8", errors="ignore")
            for name in archive.namelist()
            if "commentsDrawing" in name
        )
    assert "width:420px" in drawing_xml


def test_privacy_masking_detects_columns_by_header_and_values():
    frame = pd.DataFrame(
        {
            "성명": ["홍길동"],
            "부서": ["총무과"],
            "메모": ["연락처 010-1234-5678로 회신"],
        }
    )

    detected = PrivacyMaskingEngine().detect_maskable_columns(frame)

    assert "성명" in detected
    assert "이름" in detected["성명"]
    assert "메모" in detected
    assert "연락처" in detected["메모"]
    assert "부서" not in detected


def test_privacy_masking_respects_user_selected_columns():
    frame = pd.DataFrame(
        {
            "성명": ["홍길동", "김영희"],
            "부서": ["총무과", "회계과"],
            "연락처": ["010-1234-5678", ""],
        }
    )

    result = PrivacyMaskingEngine().mask_frame(frame, selected_columns=["부서", "연락처"])
    masked = result.masked_frame

    assert masked.loc[0, "성명"] == "홍길동"
    assert masked.loc[0, "부서"] == "*" * len("총무과")
    assert masked.loc[1, "부서"] == "*" * len("회계과")
    assert masked.loc[0, "연락처"] == "*" * len("010-1234-5678")
    assert masked.loc[1, "연락처"] == ""
    assert "사용자 지정" in set(result.records["마스킹 유형"])
    assert result.summary["masked_columns"] == "부서, 연락처"


def test_masking_batches_preserve_blanks_record_order_and_display_lengths():
    frame = pd.DataFrame({
        "성명": ["홍   길동", "   ", None],
        "비고": ["연락처 010-0000-0000", "user@example.org", pd.NA],
        "나이": [24.0, 0.0, float("nan")],
    }, index=[4, 7, 9])
    original = frame.copy()
    result = PrivacyMaskingEngine().mask_frame(frame)

    pd.testing.assert_frame_equal(frame, original)
    assert result.masked_frame["성명"].iloc[:2].tolist() == ["****", "   "]
    assert result.masked_frame["나이"].iloc[:2].tolist() == ["**", "*"]
    assert result.masked_frame.iloc[2].isna().all()
    assert result.summary["masked_cell_count"] == 5
    assert result.summary["masking_record_count"] == 7
    assert result.records[["행 번호", "컬럼명", "마스킹 유형"]].values.tolist() == [
        [6, "성명", "이름"],
        [6, "비고", "연락처"], [6, "비고", "이메일"],
        [9, "비고", "연락처"], [9, "비고", "이메일"],
        [6, "나이", "나이"], [9, "나이", "나이"],
    ]


def test_masking_marks_follow_row_order_without_truncating_records(tmp_path, monkeypatch):
    monkeypatch.setattr("vhlookup_core.privacy_masking.LARGE_MASKED_CELL_THRESHOLD", 1)
    monkeypatch.setattr("vhlookup_core.privacy_masking.LARGE_MASKED_MARK_CELL_LIMIT", 3)
    source = tmp_path / "contacts.csv"
    output = tmp_path / "masked.xlsx"
    pd.DataFrame({
        "성명": ["홍길동", "", "김영희"],
        "연락처": ["user@example.org", "010-0000-0000", "02-000-0000"],
        "부서": ["총무", "재무", "사업"],
    }).to_csv(source, index=False, encoding="utf-8-sig")
    events = []
    PrivacyMaskingEngine().write_xlsx(source, output, progress_callback=lambda p, s: events.append(p))

    assert events == sorted(events) and events[-1] == 100
    book = load_workbook(output)
    assert book.sheetnames == [SHEET_MASKED, SHEET_RECORDS]
    sheet = book[SHEET_MASKED]
    assert sheet.freeze_panes == "A2" and sheet.auto_filter.ref == "A1:C4"
    assert [cell.coordinate for row in sheet.rows for cell in row if cell.comment] == ["A2", "B2", "B3"]
    assert "유형: 연락처, 이메일" in sheet["B2"].comment.text
    assert sheet["B2"].fill.fgColor.rgb.endswith("FDE68A")
    assert sheet["A3"].value is None
    assert sheet["A4"].value == "***" and sheet["B4"].value == "*" * 11
    assert sheet["C4"].value == "사업"
    assert book[SHEET_RECORDS].max_row == 9
    with ZipFile(output) as archive:
        for entry in archive.namelist():
            assert b"user@example.org" not in archive.read(entry)


def test_empty_masking_selection_keeps_log_headers(tmp_path):
    source = tmp_path / "input.csv"
    output = tmp_path / "result.xlsx"
    source.write_text("성명,부서\n홍길동,총무\n", encoding="utf-8")
    PrivacyMaskingEngine().write_xlsx(source, output, selected_columns=[])
    book = load_workbook(output)
    assert book[SHEET_MASKED]["A2"].value == "홍길동"
    assert book[SHEET_MASKED]["A2"].comment is None
    assert list(book[SHEET_RECORDS].values) == [("행 번호", "컬럼명", "마스킹 유형", "처리 내용")]
