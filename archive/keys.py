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


def item_prefix(value) -> str:
    """품목 글이 「품목-품목코드」(예 ACMEITEM0X-0120A001)일 때 앞의 품목(Item)을 적힌 글자 그대로. 그 모양이 아니면 빈 글자."""
    text = str(value).strip() if value is not None and not isinstance(value, bool) else ""
    joined = _JOINED.match(text.casefold())
    if joined and _looks_like_code(joined.group(2)) and _looks_like_item(joined.group(1)):
        return text[:len(joined.group(1))]
    return ""


ITEM_MIN = 6      # 품목(Item)은 이보다 짧지 않다. 짧은 앞머리(M8 · REV2 · 2026 · PCT)를 품목으로 적지 않는다


def _looks_like_item(text: str) -> bool:
    """품목(Item)으로 볼 수 있는 글: 6글자 이상 · 글자와 숫자가 함께 · 품목코드 모양(8글자)은 아님. PO 작업실과 같은 규칙."""
    return (len(text) >= ITEM_MIN and any(ch.isdigit() for ch in text) and any(ch.isalpha() for ch in text)
            and not _looks_like_code(text))


def item_from(part, desc) -> str:
    """그 줄의 품목(Item): 품목코드 칸에 「품목-품목코드」로 붙어 왔으면 그 앞부분, 아니면 품명 칸의 첫 낱말에서 찾는다.

    품명 칸의 첫 낱말이 「품목-품목코드」 모양이고 그 품목코드가 이 줄의 품목코드와 같을 때만 본다. 없으면 빈 글자.
    PO 작업실의 markup.item_from 과 같은 규칙이다(tests/test_compat.py 가 견준다)."""
    found = item_prefix(part)
    if found:
        return found
    words = str(desc).split() if desc is not None and not isinstance(desc, bool) else []
    if words and item_prefix(words[0]) and item_code(words[0]) == item_code(part):
        return item_prefix(words[0])
    return ""


def squash(text) -> str:
    """공장코드 · 번호 견주기: 빈칸과 대소문자를 무시한다."""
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
