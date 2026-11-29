"""견줄 때 쓰는 열쇠와 숫자 읽기. 지금 프로그램(PO 작업실)과 같은 규칙이다."""
import re
from decimal import Decimal, Inexact, localcontext

US, EU = "1,234.56", "1.234,56"
_PLAIN = {US: re.compile(r"^([1-9]\d{0,2}(,\d{3})+|\d+)(\.\d+)?$"), EU: re.compile(r"^([1-9]\d{0,2}(\.\d{3})+|\d+)(,\d+)?$")}
_JOINED = re.compile(r"^([0-9a-z]+)-+([0-9a-z]+)$")
CODE_LENGTH = 8


class NumberError(ValueError):
    """숫자 글자를 정확히 읽을 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


def part_key(value) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip().casefold()


def _looks_like_code(text: str) -> bool:
    return len(text) == CODE_LENGTH and any(ch.isdigit() for ch in text)


def item_code(value) -> str:
    """같은 품목끼리 묶는 열쇠: '머리글자-품목코드' 로 적어도 품목코드(8글자)만 적어도 같은 품목."""
    key = part_key(value)
    joined = _JOINED.match(key)
    if joined:
        left, right = joined.groups()
        if _looks_like_code(right):
            return right
        if _looks_like_code(left):
            return left
    return key


def squash(text) -> str:
    """공장 품목코드 · 번호 견주기: 빈칸과 대소문자를 무시한다."""
    return re.sub(r"\s+", "", str(text or "")).casefold()


def po_key(po_no) -> str:
    """같은 PO 인지: 대소문자 · 빈칸 · - # _ / 를 무시한다."""
    return re.sub(r"[\s\-#_/]", "", str(po_no or "")).casefold()


def clean_spec(text) -> str:
    """사양 코드: 앞의 역슬래시 · 빈칸과 끝의 '/' 만 뗀다. 나머지는 글자 그대로."""
    return re.sub(r"\s+", "", str(text or "")).lstrip("\\").rstrip("/")


def spec_key(text) -> str:
    return clean_spec(text).upper()


def number(text, style: str, what: str) -> Decimal:
    """서류에 적힌 숫자 글자를 그대로 Decimal 로. 표기(style)에 맞지 않거나 애매하면 멈춘다(짐작하지 않는다)."""
    if not isinstance(text, str) or not text.strip():
        raise NumberError(f"{what} '{text}' 가 비었거나 글자가 아닙니다(서류의 글자 그대로 적어야 합니다)")
    if style not in _PLAIN:
        raise NumberError(f"숫자표기 '{style}' 를 모릅니다('{US}' 또는 '{EU}')")
    body = text.strip()
    if not _PLAIN[style].match(body):
        raise NumberError(f"{what} '{text}' 를 숫자표기 {style} 로 정확히 읽을 수 없습니다")
    if style == EU:
        body = body.replace(".", "").replace(",", ".")
    return Decimal(body.replace(",", ""))


def exact(compute):
    """정확한 계산. 반올림될 일이 생기면 예외로 멈춘다."""
    with localcontext() as ctx:
        ctx.prec = 60
        ctx.traps[Inexact] = True
        return compute()


def show(value: Decimal) -> str:
    text = format(value, "f")
    return text.rstrip("0").rstrip(".") if "." in text else text
