from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any

import pandas as pd

from vhlookup_core.normalization import display_value, is_blank, normalize_header


# "연락처010-1234-5678로"처럼 앞뒤에 글자가 붙거나 "010 1234 5678", "02)123-4567", "900101 1234567"처럼 적어도 찾는다.
# 전자우편은 낱말 첫머리에서만 찾는다. 이 조건이 없으면 긴 글에서 시간이 글자 수의 제곱으로 는다.
RRN_RE = re.compile(r"(?<!\d)\d{6}\s?-?\s?[1-8]\d{6}(?!\d)")
PHONE_RE = re.compile(r"(?<!\d)(?:\+82[-.\s]?\(?0?\)?[1-9]\d?|\(?0[1-9]\d{0,2}\)?)[-.\s]{0,2}\d{3,4}[-.\s]?\d{4}(?!\d)")
EMAIL_RE = re.compile(r"(?<![\w.+-])[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
PHONE_SHORT_HEADERS = ("전화", "hp", "tel")  # 제목 전체가 이 말일 때만 연락처로 본다. "전화민원 건수"는 아니다.
PHONE_HEADERS = ("연락처", "전화번호", "휴대폰", "핸드폰", "휴대전화", "자택전화", "직통전화", "내선번호", "phone", "mobile")
LICENSE_HEADERS = ("면허번호", "면허증번호")  # 운전면허의 면허번호도 고유식별정보다(개인정보 보호법 시행령 제19조).
# 제목 전체가 이 말일 때만 사람 이름으로 본다. "대상자 수", "평가자1 (종합평가)"는 이름이 아니다.
PERSON_TITLE_RE = re.compile(
    r"(?:신청인|신청자|신고인|신고자|작성자|보고자|검토자|승인자|결재자|확인자|접수자|처리자|등록자|수정자|입력자|담당|인계자|인수자|평가자|피평가자"
    r"|평가위원|심사위원|면접위원|면접관|위원|위원장|대상자|참석자|참가자|참여자|교육생|수강생|수료자|강사|추천인|추천자|후보자|지원자|응시자|합격자"
    r"|퇴직자|휴직자|대체자|수급자|수령인|수령자|수취인|계약자|피해자|행위자|참고인|진정인|피진정인|직원|사원|교직원|근로자|부서장|팀장|대표자|보호자"
    r"|배우자|자녀|가족|부양가족|세대주|실명)(?:명|성명|이름)?(?:한글|국문|영문|한자|정|부)?\d*"
    r"|(?:full|employee|emp|user|staff|kor|eng)?(?:name|nm)"
)
NOT_PERSON_VALUES = {"해당", "비해당", "해당없음", "대상", "비대상", "있음", "없음", "여부", "미정"}
# 위에 없는 제목이라도 사람을 뜻하는 말로 끝나고 값이 거의 이름이면 이름 열로 본다. "기안(접수)자", "챙길 사람", "1차 평정자"
PERSON_ENDING_RE = re.compile(
    r".*(?:자|민원인|[^확승할원법개라날]인|사람|교수|직원|사원|위원|교원|임원|팀원|연구원|상담원|조합원|구성원|[과팀부실국단소속회점트터]장"
    r"|면접관|감독관|조사관|심사관|담당관|author|writer|owner|manager|member|assignee|reviewer|approver)"
    r"(?:성명|이름|명)?(?:제?\d+(?:차|번|순위)?)?"
)
NAME_VALUE_RE = re.compile(
    r"[김이박최정강조윤장임한오서신권황안송류유전홍고문양손배백허남심노하곽성차주우구민나진지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용]"
    r"[가-힣]{2}(?![가-힣])"
)


@dataclass(frozen=True)
class PrivacyRule:
    category: str
    severity: str
    header_keywords: tuple[str, ...]
    action: str


PRIVACY_RULES = (
    PrivacyRule(
        category="개인 식별 이름",
        severity="주의",
        header_keywords=("성명", "이름", "직원명", "담당자", "담당자명", "대상자명", "신청자명"),
        action="결과 공유 전 이름 컬럼이 필요한 대상에게만 전달되는지 확인하세요.",
    ),
    PrivacyRule(
        category="연락처",
        severity="주의",
        header_keywords=PHONE_HEADERS,
        action="외부 공유 전 연락처 컬럼 필요 여부를 확인하세요.",
    ),
    PrivacyRule(
        category="이메일",
        severity="주의",
        header_keywords=("이메일", "메일", "email", "e-mail"),
        action="이메일 주소가 포함된 결과는 배포 범위를 제한하세요.",
    ),
    PrivacyRule(
        category="주소",
        severity="주의",
        header_keywords=("주소", "거주지", "소재지", "본적", "등록기준지", "address"),
        action="주소 정보가 포함된 경우 비공개 저장 위치에 보관하세요.",
    ),
    PrivacyRule(
        category="계좌 정보",
        severity="높음",
        header_keywords=("계좌", "계좌번호", "통장번호", "카드번호", "은행", "예금주", "bank", "account"),
        action="계좌 정보는 결과 공유 전 마스킹 또는 별도 보관을 검토하세요.",
    ),
    PrivacyRule(
        category="고유식별정보",
        severity="높음",
        header_keywords=("주민등록", "주민번호", "외국인등록", "외국인번호", "고유식별", "여권", *LICENSE_HEADERS, "rrn", "passport"),
        action="고유식별정보는 최소 처리 원칙에 따라 포함 여부를 재검토하세요.",
    ),
    PrivacyRule(
        category="성별",
        severity="주의",
        header_keywords=("성별", "남녀", "gender", "sex"),
        action="성별 정보가 필요한 대상에게만 전달되는지 확인하세요.",
    ),
    PrivacyRule(
        category="나이",
        severity="주의",
        header_keywords=("나이", "연령", "만나이", "age"),
        action="나이 또는 연령 정보가 필요한 대상에게만 전달되는지 확인하세요.",
    ),
    PrivacyRule(
        category="생년월일",
        severity="높음",
        header_keywords=("생년월일", "생년", "생일", "출생일", "출생연", "출생년", "birth", "birthday", "dateofbirth", "dob"),
        action="생년월일 정보는 공유 전 마스킹 또는 삭제를 검토하세요.",
    ),
)

# "발생일", "발생년월"은 생일이 아니고, "2026-12-01 생산부"의 "생"도 출생이 아니다.
BIRTHDATE_KEYWORDS = r"(?:(?<!발)생년월일|(?<!발)생년|(?<!발)생일|출생일|출생연월일|birth\s*date|birthday|date\s*of\s*birth|dob)"
BIRTHDATE_SUFFIX = r"(?:생(?![산활략성명태물기애리계존])|출생)"
BIRTHDATE_VALUE_PATTERN = (
    r"(?:\d{4}[./-]\d{1,2}[./-]\d{1,2}"
    r"|\d{2}[./-]\d{1,2}[./-]\d{1,2}"
    r"|\d{2,4}\s*년\s*\d{1,2}\s*월\s*\d{1,2}\s*일"
    r"|\d{8}"
    r"|\d{6})"
)
BIRTHDATE_CONTEXT_RE = re.compile(
    rf"(?:{BIRTHDATE_KEYWORDS}\s*[:：]?\s*{BIRTHDATE_VALUE_PATTERN}|{BIRTHDATE_VALUE_PATTERN}\s*{BIRTHDATE_SUFFIX})",
    re.IGNORECASE,
)

PATTERN_RULES = (
    ("이메일 패턴", "주의", EMAIL_RE, "이메일 주소 패턴이 감지되었습니다."),
    ("고유식별번호 패턴", "높음", RRN_RE, "주민등록번호 또는 외국인등록번호로 보이는 패턴이 감지되었습니다."),
    ("생년월일 패턴", "높음", BIRTHDATE_CONTEXT_RE, "생년월일로 보이는 패턴이 감지되었습니다."),
    ("전화번호 패턴", "주의", PHONE_RE, "전화번호로 보이는 패턴이 감지되었습니다."),
)


_CAMEL_RE = re.compile(r"(?<=[a-z])(?=[A-Z])")
_AGE_WORD_RE = re.compile(r"(?<![a-z])ages?(?![a-z])")


def header_has(title: object, keywords: tuple[str, ...]) -> bool:
    """열 이름에 개인정보를 뜻하는 말이 있는지 본다. '사유발생일'의 '생일', 'wage'의 'age'처럼 다른 낱말 속의 글자는 세지 않는다."""
    normalized = normalize_header(title).replace("발생", "")
    for keyword in keywords:
        if keyword == "age":
            if _AGE_WORD_RE.search(_CAMEL_RE.sub(" ", display_value(title)).lower()):
                return True
        elif keyword and normalize_header(keyword) in normalized:
            return True
    return False


def is_person_column(title: object, values: pd.Series) -> bool:
    """'작성자'처럼 사람을 가리키는 제목의 열에 이름이 들었는지 본다. 인원수나 '해당', 'Y'만 적힌 열은 아니다."""
    normalized = normalize_header(title)
    if not PERSON_TITLE_RE.fullmatch(normalized):
        if not PERSON_ENDING_RE.fullmatch(normalized):
            return False
        texts = [text for text in (display_value(value).strip() for value in values) if text]
        return bool(texts) and sum(bool(NAME_VALUE_RE.match(text)) for text in texts) >= 0.6 * len(texts)
    texts = (display_value(value).replace(" ", "") for value in values)
    return any(len(text) > 1 and text not in NOT_PERSON_VALUES and not any(letter.isdigit() for letter in text) for text in texts)


class PrivacyScanner:
    def scan_frame(self, frame: pd.DataFrame) -> list[dict[str, Any]]:
        records: list[dict[str, Any]] = []
        if frame.empty:
            return records
        records.extend(self._scan_headers(frame))
        records.extend(self._scan_patterns(frame))
        return dedupe_records(records)

    def _scan_headers(self, frame: pd.DataFrame) -> list[dict[str, Any]]:
        records = []
        for column in frame.columns:
            normalized = normalize_header(column)
            for rule in PRIVACY_RULES:
                short_phone = rule.category == "연락처" and normalized in PHONE_SHORT_HEADERS
                person = rule.category == "개인 식별 이름" and is_person_column(column, frame[column])
                if short_phone or person or header_has(column, rule.header_keywords):
                    records.append(
                        {
                            "점검 유형": rule.category,
                            "위험도": rule.severity,
                            "컬럼명": str(column),
                            "발견 기준": "컬럼명",
                            "감지 건수": int(frame[column].map(lambda value: not is_blank(value)).sum()),
                            "조치 안내": rule.action,
                        }
                    )
        return records

    def _scan_patterns(self, frame: pd.DataFrame) -> list[dict[str, Any]]:
        records = []
        for column in frame.columns:
            values = frame[column].map(display_value)
            for category, severity, pattern, message in PATTERN_RULES:
                count = int(values.map(lambda value: bool(value and pattern.search(value))).sum())
                if count:
                    records.append(
                        {
                            "점검 유형": category,
                            "위험도": severity,
                            "컬럼명": str(column),
                            "발견 기준": message,
                            "감지 건수": count,
                            "조치 안내": "개별 값은 리포트에 저장하지 않았습니다. 원본 파일에서 필요 여부를 확인하세요.",
                        }
                    )
        return records


def dedupe_records(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    seen = set()
    deduped = []
    for record in records:
        key = (record.get("점검 유형"), record.get("컬럼명"), record.get("발견 기준"))
        if key in seen:
            continue
        seen.add(key)
        deduped.append(record)
    return deduped
