from __future__ import annotations

import re
from difflib import SequenceMatcher
from functools import lru_cache

from vhlookup_core import normalization
from vhlookup_core.models import ColumnMapping


# 열이 많은 표에서는 같은 이름을 짝마다 다시 다듬게 되므로 결과를 기억한다.
normalize_header = lru_cache(maxsize=4096, typed=True)(normalization.normalize_header)

SYNONYMS: dict[str, tuple[str, ...]] = {
    "사번": ("사번", "직원번호", "직원id", "employeeid", "empid", "id"),
    "성명": ("성명", "이름", "직원명", "담당자명", "대상자명", "신청자명", "name", "employee"),
    "부서": ("부서", "소속", "팀", "부서명", "담당부서", "department", "dept"),
    "직급": ("직급", "직위", "position", "rank", "grade"),
    "일자": ("일자", "날짜", "기준일", "작성일", "제출일", "date", "day"),
    "금액": ("금액", "금원", "지급액", "교부액", "집행액", "신청액", "amount", "price", "cost"),
    "학교코드": ("학교코드", "기관코드", "schoolcode", "orgcode"),
    "기관코드": ("기관코드", "제출기관코드", "학교코드", "부서코드", "소속코드", "orgcode", "agencycode"),
    "학교명": ("학교명", "기관명", "학교", "부서명", "제출기관", "schoolname", "orgname"),
    "기관명": ("기관명", "학교명", "부서명", "소속기관", "제출기관", "orgname", "agency"),
    "연락처": ("연락처", "전화번호", "휴대폰", "휴대폰번호", "휴대전화", "휴대전화번호", "핸드폰", "핸드폰번호", "내선번호", "phone", "mobile"),
    "이메일": ("이메일", "메일", "email", "e-mail"),
    "담당자": ("담당자", "담당자명", "작성자", "담당", "manager", "owner"),
    "사업명": ("사업명", "사업", "프로그램명", "과제명", "project", "program"),
    "항목": ("항목", "세부항목", "구분", "내역", "item", "category"),
    "지급월": ("지급월", "월", "귀속월", "기준월", "month"),
    "단가": ("단가", "기준단가", "지급단가", "unitprice"),
    "예산과목": ("예산과목", "세목", "목", "세부사업", "budgetcode", "budgetitem"),
    "이수여부": ("이수여부", "수료여부", "완료여부", "completion", "completed"),
    "교육명": ("교육명", "과정명", "교육과정", "training", "course"),
    "비고": ("비고", "메모", "참고", "특이사항", "remark", "note"),
    "현원": ("현원", "인원수", "인원", "현재인원", "headcount"),
}
SYNONYM_GROUPS = tuple(frozenset(map(normalize_header, aliases)) for aliases in SYNONYMS.values())
# 이름이 닮았어도 서로 다른 값을 담는 말. '금액'처럼 넓은 말은 '지급액'과 맞추지만 '신청액'과 '지급액'은 다른 열이다.
DISTINCT_AMOUNTS = (
    ("정원", "현원"), ("신청액", "교부액", "집행액", "지급액"), ("지급월", "귀속월", "기준월"), ("기준단가", "지급단가"), ("소득세", "지방소득세"),
)
# 글자를 담는 열은 값까지 겹치면 같은 열일 수 있어 이름만으로 맞추지 않는다.
DISTINCT_LABELS = (("직급", "직위"), ("휴대폰", "내선"), ("담당자", "대상자", "신청자"), ("부서", "기관"), ("부서", "학교"))
# 이름의 끝말로 아는 값의 종류. 종류가 다르면 앞말이 같아도 다른 열이다(작성자와 작성일자, 부서명과 부서코드).
KIND_ENDINGS = {
    "번호": ("번호", "코드", "사번", "id", "code"),
    "연락처": ("연락처", "전화", "전화번호", "휴대폰", "휴대폰번호", "휴대전화번호", "핸드폰번호", "내선", "내선번호", "phone", "mobile"),
    "메일": ("메일", "메일주소", "email"),
    "계좌": ("계좌", "계좌번호"),
    "날짜": ("일", "일자", "날짜", "date"),
    "월": ("월", "month"),
    "기간": ("기간",),
    "시간": ("시간",),
    "일수": ("일수",),
    "금액": ("액", "비", "수당", "급여", "임금", "보수", "연봉", "기본급", "성과급", "상여금", "소득세", "주민세"),
    "인원": ("인원", "인원수", "현원", "정원"),
    "건수": ("건수",),
    "점수": ("점수",),
    "사유": ("사유",),
    "여부": ("여부",),
    "업무": ("업무",),
    "장": ("부서장", "팀장", "기관장", "학교장", "센터장"),
    "사람": ("자",),
    "조직": ("부서", "부서명", "팀", "팀명", "소속", "기관", "기관명", "학교", "학교명"),
}
KIND_BY_ENDING = {ending: kind for kind, endings in KIND_ENDINGS.items() for ending in endings}
# '담당자'와 '담당', '부서'와 '부서구분'처럼 한쪽에 끝말이 없으면 같은 열일 수 있는 종류
OPEN_KINDS = {None, "사람", "조직"}

_DIGITS_RE = re.compile(r"\d+")
_UNIT_RE = re.compile(r"(?<=\S)\s*[(\[（][^)\]）]*[)\]）]\s*$")


@lru_cache(maxsize=4096, typed=True)
def value_kind(name: object) -> str | None:
    """이름의 끝말로 본 값의 종류. '금액(원)', '금액__2'는 괄호와 번호를 떼고 본다."""
    text = normalize_header(_UNIT_RE.sub("", str(name))).rstrip("0123456789_")
    if text in {"번호", "순번", "연번", "no"}:
        return "순번"
    return next((KIND_BY_ENDING[text[start:]] for start in range(len(text)) if text[start:] in KIND_BY_ENDING), None)


def kinds_conflict(left: object, right: object) -> bool:
    kinds = {value_kind(left), value_kind(right)}
    return len(kinds) == 2 and not (None in kinds and kinds <= OPEN_KINDS)


def numbers_differ(left: object, right: object) -> bool:
    """"1월 급여"와 "11월 급여"처럼 이름 속 숫자가 다르면 값이 같아도 다른 열이다."""
    left_digits = _DIGITS_RE.findall(normalize_header(left))
    right_digits = _DIGITS_RE.findall(normalize_header(right))
    return bool(left_digits and right_digits and left_digits != right_digits)


def names_conflict(left: object, right: object, distinct_terms: tuple[tuple[str, ...], ...] = DISTINCT_AMOUNTS) -> bool:
    """숫자나 뜻이 달라 다른 열로 볼 이름인지. 정원과 현원은 값이 우연히 같을 때가 많아 값이 겹쳐도 맞추지 않는다."""
    if numbers_differ(left, right):
        return True
    names = normalize_header(left), normalize_header(right)
    for terms in distinct_terms:
        first, second = (_longest_terms(terms, name) for name in names)
        if first and second and not first & second:
            return True
    return False


def _longest_terms(terms: tuple[str, ...], name: str) -> set[str]:
    """이름에 든 말. '지방소득세'에서 '소득세'를 따로 세지 않는다."""
    found = {term for term in terms if term in name}
    return {term for term in found if not any(term != other and term in other for other in found)}


class ColumnMapper:
    def map_columns(
        self,
        source_headers: list[str] | tuple[str, ...],
        target_headers: list[str] | tuple[str, ...],
        saved_mappings: dict[str, str] | None = None,
        threshold: float = 0.72,
    ) -> ColumnMapping:
        saved_mappings = saved_mappings or {}
        source_to_target: dict[str, str] = {}
        target_to_source: dict[str, str] = {}
        confidence_by_target: dict[str, float] = {}
        warnings: list[str] = []

        available_sources = list(dict.fromkeys(source_headers))
        open_targets = list(dict.fromkeys(target_headers))
        for target in list(open_targets):
            saved_source = saved_mappings.get(target)
            if saved_source in available_sources:
                self._assign(source_to_target, target_to_source, confidence_by_target, saved_source, target, 1.0)
                available_sources.remove(saved_source)
                open_targets.remove(target)

        # 앞에 있는 컬럼이 비슷한 이름을 먼저 가져가지 않도록 점수가 높은 짝부터 맺는다.
        scored_pairs = [
            (score, target_order, source_order, source, target)
            for target_order, target in enumerate(open_targets)
            for source_order, source in enumerate(available_sources)
            if (score := self._score(source, target)) >= threshold
        ]
        scored_pairs.sort(key=lambda item: (-item[0], item[1], item[2]))
        candidates_by_target: dict[str, list[tuple[float, str]]] = {}
        for score, _target_order, _source_order, source, target in scored_pairs:
            candidates_by_target.setdefault(target, []).append((score, source))
        for score, _target_order, _source_order, source, target in scored_pairs:
            if target in target_to_source or source in source_to_target:
                continue
            if any(
                other != source and other not in source_to_target and score - other_score < 0.05
                for other_score, other in candidates_by_target[target]
            ):
                warnings.append(f"{target}: 비슷한 컬럼 후보가 2개 이상입니다. 매칭을 확인하세요.")
            self._assign(source_to_target, target_to_source, confidence_by_target, source, target, score)

        # 화면과 결과의 컬럼 순서는 표준 컬럼 순서를 따른다.
        target_to_source = {target: target_to_source[target] for target in target_headers if target in target_to_source}
        source_to_target = {source: target for target, source in target_to_source.items()}

        unmapped = tuple(target for target in target_headers if target not in target_to_source)
        if unmapped:
            warnings.append("일부 표준 컬럼을 자동 매칭하지 못했습니다.")
        return ColumnMapping(
            source_to_target=source_to_target,
            target_to_source=target_to_source,
            confidence_by_target=confidence_by_target,
            unmapped_targets=unmapped,
            warnings=tuple(warnings),
        )

    def _assign(
        self,
        source_to_target: dict[str, str],
        target_to_source: dict[str, str],
        confidence_by_target: dict[str, float],
        source: str,
        target: str,
        score: float,
    ) -> None:
        source_to_target[source] = target
        target_to_source[target] = source
        confidence_by_target[target] = round(score, 4)

    def _score(self, source: str, target: str) -> float:
        source_norm = normalize_header(source)
        target_norm = normalize_header(target)
        if source_norm == target_norm:
            return 1.0
        if names_conflict(source, target, DISTINCT_AMOUNTS + DISTINCT_LABELS):
            return 0.0
        if self._same_synonym_group(source_norm, target_norm):
            return 0.94
        if kinds_conflict(source, target):
            return 0.0
        same_kind = value_kind(source) is not None and value_kind(source) == value_kind(target)
        if self._contains_synonym_for_target(source_norm, target_norm, same_kind):
            return 0.90
        if source_norm in target_norm or target_norm in source_norm:
            return 0.86
        matcher = SequenceMatcher(None, source_norm, target_norm)
        # 글자 하나만 바뀌어도 뜻이 달라진다(직책수당과 직무수당). 글자를 더 적거나 덜 적은 이름만 같은 열로 본다.
        changes = {tag for tag, *_ in matcher.get_opcodes()} - {"equal"}
        return matcher.ratio() if len(changes) == 1 and "replace" not in changes else 0.0

    def _same_synonym_group(self, source_norm: str, target_norm: str) -> bool:
        return any(source_norm in group and target_norm in group for group in SYNONYM_GROUPS)

    def _contains_synonym_for_target(self, source_norm: str, target_norm: str, same_kind: bool) -> bool:
        """'목', '월'처럼 한 글자인 별칭은 다른 말에 섞이기 쉬워 값의 종류까지 같을 때만 쓴다."""
        return any(
            target_norm in group and any(alias in source_norm for alias in group if len(alias) > 1 or same_kind)
            for group in SYNONYM_GROUPS
        )
