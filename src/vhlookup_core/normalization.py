from __future__ import annotations

import math
import re
import unicodedata
from datetime import date, datetime, timedelta
from numbers import Number
from typing import Iterable

import pandas as pd


_SPACE_RE = re.compile(r"\s+")
_HEADER_PUNCT_RE = re.compile(r"[\s_\-./\\()\[\]{}:;|]+")
_NUMBER_RE = re.compile(r"[-+]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?")
_DATE_RE = re.compile(
    r"(\d{4})\s*(?:[-./]|년)\s*(\d{1,2})\s*(?:[-./]|월)\s*(\d{1,2})\s*[일.]?(?:\s*\([월화수목금토일]\))?|(\d{4})(\d{2})(\d{2})"
)


def is_blank(value: object) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    if pd.isna(value):
        return True
    return str(value).strip() == ""


def display_value(value: object) -> str:
    if is_blank(value):
        return ""
    if isinstance(value, datetime):
        # 엑셀 시각은 소수로 저장돼 1초 미만 오차가 생기므로 초 단위로 맞춘다.
        value = datetime(value.year, value.month, value.day, value.hour, value.minute, value.second) + timedelta(
            seconds=round(value.microsecond / 1_000_000)
        )
        if (value.hour, value.minute, value.second) == (0, 0, 0):
            return value.date().isoformat()
        return value.isoformat(sep=" ")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return _SPACE_RE.sub(" ", str(value).strip())


def read_number(value: object) -> float | None:
    """칸에 적힌 수. 쉼표는 세 자리마다 찍혔을 때만 받고('1,2'는 수가 아니다) △는 음수로 읽는다."""
    if isinstance(value, bool) or is_blank(value):
        return None
    if isinstance(value, Number):
        return float(value)
    text = unicodedata.normalize("NFKC", str(value)).replace("\u2212", "-").strip()
    text = re.sub(r"\s*원$|^[₩$]\s*", "", text)
    text = re.sub(r"^([-+△])\s*", lambda sign: "-" if sign[1] == "△" else sign[1], text)
    return float(text.replace(",", "")) if _NUMBER_RE.fullmatch(text) else None


def read_date(value: object) -> date | None:
    """연월일이 모두 적힌 날짜. 달력에 없는 날(2026-02-30)과 시각이 붙은 값은 None이다."""
    if is_blank(value):
        return None
    found = _DATE_RE.fullmatch(unicodedata.normalize("NFKC", display_value(value)))
    if not found:
        return None
    try:
        return date(*(int(part) for part in found.groups() if part))
    except ValueError:
        return None


def only_notation_differs(left: object, right: object) -> bool:
    """적은 글자만 다르고 값은 같은가. 쉼표, 소수점 뒤 0, 날짜 구분 기호의 차이다."""
    texts = [display_value(value) for value in (left, right)]
    numbers = [read_number(value) for value in (left, right)]
    if None not in numbers:
        # 앞자리 0은 사번일 수 있고 '2026.10'은 10월일 수 있어 다른 값으로 둔다. 글자끼리는 쉼표가 있을 때만 수로 본다.
        if any(re.match(r"[-+]?0\d|(?:19|20)\d\d\.\d{1,2}$", text) for text in texts):
            return False
        if not any("," in text or isinstance(value, Number) for text, value in zip(texts, (left, right))):
            return False
        return f"{numbers[0]:.15g}" == f"{numbers[1]:.15g}"
    found = read_date(left)
    return found is not None and found == read_date(right)


def normalize_header(value: object) -> str:
    text = unicodedata.normalize("NFKC", display_value(value)).lower()
    return _HEADER_PUNCT_RE.sub("", text)


def normalize_key_value(value: object, mode: str = "text") -> str:
    text = unicodedata.normalize("NFKC", display_value(value))
    text = _SPACE_RE.sub(" ", text).strip()
    if mode == "loose_numeric" and re.fullmatch(r"0*\d+", text):
        stripped = text.lstrip("0")
        return stripped or "0"
    return text


def sort_ranks(values: pd.Series) -> pd.Series:
    """기준열로 줄 세울 때의 순서. 숫자(글자로 적힌 것 포함)는 크기순, 글자는 그다음, 빈칸은 맨 뒤다."""

    def place(value: object) -> tuple[int, float, str]:
        text = normalize_key_value(value)
        if not text:
            return (2, 0.0, "")
        if re.fullmatch(r"\d+(?:\.\d+)?", text):
            return (0, float(text), text)
        return (1, 0.0, text)

    places = [place(value) for value in values]
    ranks = {found: rank for rank, found in enumerate(sorted(set(places)))}
    return pd.Series([ranks[found] for found in places], index=values.index)


def normalize_key_parts(values: Iterable[object], mode: str = "text") -> str:
    parts = [normalize_key_value(value, mode) for value in values]
    if not all(parts):
        return ""
    return "\x1f".join(parts)


def looks_like_numeric_id_mismatch(left: object, right: object) -> bool:
    left_text = normalize_key_value(left, "text")
    right_text = normalize_key_value(right, "text")
    if left_text == right_text:
        return False
    return normalize_key_value(left, "loose_numeric") == normalize_key_value(
        right, "loose_numeric"
    )


TOTAL_LABELS = frozenset({"합계", "총계", "소계", "총합계", "누계", "계", "total", "subtotal", "grandtotal"})


def is_total_label(value: object) -> bool:
    # 모든 이름에 '계'나 'total'이 들어 있으므로 먼저 거른다. 급여 조회 화면을 내려받으면 'TOTAL'로 적힌다.
    if not isinstance(value, str) or not ("계" in value or "total" in value.lower()):
        return False
    return re.sub(r"[\s\[\]()<>*·:]", "", value).lower() in TOTAL_LABELS


def total_row_mask(frame: pd.DataFrame) -> pd.Series:
    """원본에 있던 '합계', '소계' 줄. 모든 줄이 합계 줄이면 원자료로 본다."""
    found = pd.Series(False, index=frame.index)
    for position in range(frame.shape[1]):
        column = frame.iloc[:, position]
        if pd.api.types.is_object_dtype(column) or pd.api.types.is_string_dtype(column):  # pandas 3은 글자 열이 str이다.
            found |= column.map(is_total_label).astype(bool)
    return found if not found.all() else ~found
