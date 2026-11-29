"""읽은 내용 파일(JSON): 모양 검사와 짝 맞추기에 쓸 모양으로 바꾸기.

Claude 가 서류 하나를 읽어 적은 파일이다. 숫자 · 코드는 서류의 글자 그대로 적혀 있고, 여기서 정확히 읽을 수 있는지 본다.
"""
import json
import re
from decimal import Decimal
from pathlib import Path

from archive.keys import NumberError, clean_spec, exact, item_code, number, po_key, show, squash
from archive.matching import Cidn, Po, PoLine, Problem, ShipLine, Shipment

READ, UNREAD, SKIP = "읽음", "읽지 못함", "해당 없음"
PO, FCI, FDN, CCI, CDN = "고객PO", "공장CI", "공장DN", "고객CI", "고객DN"
KINDS = (PO, FCI, FDN, CCI, CDN)
_DAY = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def _text(doc: dict, key: str, errors: list[str], where: str, required: bool = True) -> str:
    value = doc.get(key, "")
    if not isinstance(value, str):
        errors.append(f"{where} 의 '{key}' 가 글자가 아닙니다(따옴표로 감싼 글자로 적으세요)")
        return ""
    if required and not value.strip():
        errors.append(f"{where} 에 '{key}' 가 비었습니다")
    return value.strip()


def _day(doc: dict, key: str, errors: list[str], where: str) -> str:
    value = _text(doc, key, errors, where, required=False)
    if value and not _DAY.match(value):
        errors.append(f"{where} 의 '{key}' 값 '{value}' 는 YYYY-MM-DD 모양이 아닙니다(서류에서 읽을 수 없으면 비워 두세요)")
        return ""
    return value


def _ascii(value: str, key: str, errors: list[str], where: str) -> None:
    odd = [ch for ch in value if not 32 <= ord(ch) < 127]
    if odd:
        errors.append(f"{where} 의 '{key}' 값 '{value}' 에 영문 · 숫자 · 기호가 아닌 글자({''.join(odd)})가 있습니다. 서류를 다시 보세요")


def check(body, name: str = "") -> list[str]:
    """읽은 내용 파일 하나의 고쳐야 할 곳들. 비면 정상."""
    errors: list[str] = []
    if not isinstance(body, dict):
        return ["파일 전체가 { } 로 감싼 한 덩어리가 아닙니다"]
    state = body.get("읽기상태")
    if state not in (READ, UNREAD, SKIP):
        return [f"'읽기상태' 는 「{READ}」 · 「{UNREAD}」 · 「{SKIP}」 가운데 하나여야 합니다"]
    if name and body.get("지문") != name:
        errors.append(f"'지문' 이 파일 이름({name})과 다릅니다. next 가 알려 준 지문을 글자 그대로 적으세요")
    docs = body.get("서류", [])
    if not isinstance(docs, list):
        return errors + ["'서류' 는 [ ] 로 감싼 목록이어야 합니다"]
    if state == UNREAD and not str(body.get("읽지못한이유", "")).strip():
        errors.append("「읽지 못함」이면 '읽지못한이유' 를 적으세요")
    if state != READ:
        return errors
    if not docs:
        return errors + ["「읽음」인데 '서류' 가 비었습니다(읽을 서류가 아니면 「해당 없음」)"]
    for n, doc in enumerate(docs, start=1):
        kind = doc.get("종류") if isinstance(doc, dict) else None
        where = f"서류 {n}({kind})"
        if kind not in KINDS:
            errors.append(f"서류 {n} 의 '종류' 는 {' · '.join(KINDS)} 가운데 하나여야 합니다")
            continue
        style = doc.get("숫자표기", "")
        items = doc.get("품목")
        if not isinstance(items, list) or not items:
            errors.append(f"{where} 에 '품목' 이 없습니다")
            continue
        if kind in (PO, CCI, CDN):
            _text(doc, "PO번호", errors, where)
        if kind == PO:
            _day(doc, "발주일", errors, where)
            _text(doc, "고객명", errors, where, required=False)
        if kind in (CCI, CDN):
            _day(doc, "날짜", errors, where)
        if kind in (FCI, FDN):
            _ascii(_text(doc, "공장번호", errors, where), "공장번호", errors, where)
            _ascii(_text(doc, "공장주문번호", errors, where, required=False), "공장주문번호", errors, where)
            _day(doc, "공장주문일", errors, where)
            _day(doc, "날짜", errors, where)
        for m, item in enumerate(items, start=1):
            at = f"{where} 품목 {m}"
            if not isinstance(item, dict):
                errors.append(f"{at} 이 {{ }} 한 덩어리가 아닙니다")
                continue
            try:
                number(item.get("수량"), style, f"{at} 의 수량")
            except NumberError as e:
                errors.append(str(e))
            if kind in (FCI, FDN):
                _ascii(_text(item, "공장품목코드", errors, at), "공장품목코드", errors, at)
                _ascii(_text(item, "사양코드", errors, at, required=False), "사양코드", errors, at)
            else:
                _text(item, "고객품목코드", errors, at)
            if kind == PO and str(item.get("줄", "")).strip() and not str(item.get("줄")).strip().isdigit():
                errors.append(f"{at} 의 '줄' 값 '{item.get('줄')}' 가 숫자가 아닙니다(서류에 줄 번호가 없으면 비워 두세요)")
    return errors


def load(path: Path) -> tuple["dict | None", list[str]]:
    """(내용, 고쳐야 할 곳들). 읽을 수 없으면 내용은 None."""
    try:
        body = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as e:
        return None, [f"파일을 읽을 수 없습니다(JSON 모양이 아님): {e}"]
    errors = check(body, Path(path).stem)
    return (body if not errors else None), errors


def _price(text, style: str) -> "Decimal | None":
    """단가는 짝을 가릴 때만 쓴다. 읽을 수 없으면 없는 것으로 본다(서류 읽기를 막지 않는다)."""
    try:
        return number(text, style, "단가")
    except NumberError:
        return None


def build(files: list[tuple[str, dict]]) -> tuple[list[Po], list[Shipment], list[Cidn], list[Problem]]:
    """한 고객의 읽은 내용들(파일 경로, 내용)을 고객 PO · 공장 출하 · 고객 CI/DN 으로 묶는다."""
    pos: list[Po] = []
    problems: list[Problem] = []
    factory: dict[str, list[tuple[str, dict]]] = {}
    customer_docs: dict[tuple, dict[str, list[Cidn]]] = {}
    for rel, body in files:
        for doc in body.get("서류", []):
            kind, style = doc["종류"], doc.get("숫자표기", "")
            if kind == PO:
                lines = []
                for n, item in enumerate(doc["품목"], start=1):
                    no = str(item.get("줄", "")).strip()
                    lines.append(PoLine(int(no) if no else n, item["고객품목코드"].strip(), str(item.get("품명", "") or "").strip(),
                                        number(item["수량"], style, "수량"), _price(item.get("단가"), style)))
                if len({l.line for l in lines}) != len(lines):          # 줄 번호가 겹치면 차례대로 다시 센다
                    for n, l in enumerate(lines, start=1):
                        l.line = n
                pos.append(Po(doc["PO번호"].strip(), doc.get("발주일", "").strip(), str(doc.get("고객명", "") or "").strip(), lines, rel))
            elif kind in (FCI, FDN):
                factory.setdefault(squash(doc["공장번호"]), []).append((rel, doc))
            else:
                lines = {}
                for item in doc["품목"]:
                    part = item["고객품목코드"].strip()
                    qty = number(item["수량"], style, "수량")
                    lines[item_code(part)] = (part, exact(lambda: lines.get(item_code(part), (part, Decimal(0)))[1] + qty))
                one = Cidn(doc["PO번호"].strip(), doc.get("날짜", "").strip(), list(lines.values()), rel)
                sig = (po_key(one.po_no), tuple(sorted((item_code(p), q) for p, q in one.lines)))
                copies = customer_docs.setdefault(sig, {}).setdefault(kind, [])
                mark = str(doc.get("서류번호", "") or "").strip() or one.date
                if all(c.mark != mark for c in copies):
                    one.mark = mark
                    copies.append(one)
    cidns: list[Cidn] = []
    for kinds in customer_docs.values():               # 같은 출하의 고객 CI 와 DN 은 하나로 센다(많은 쪽의 장 수만큼)
        cidns.extend(max(kinds.values(), key=len))

    shipments: list[Shipment] = []
    for group in factory.values():
        number_text = group[0][1]["공장번호"].strip()
        what = f"공장 번호 {number_text}"
        sums: dict[str, dict[str, Decimal]] = {FCI: {}, FDN: {}}
        info: dict[str, list] = {}
        for _, doc in group:
            style = doc.get("숫자표기", "")
            for item in doc["품목"]:
                key = squash(item["공장품목코드"])
                qty = number(item["수량"], style, "수량")
                sums[doc["종류"]][key] = exact(lambda: sums[doc["종류"]].get(key, Decimal(0)) + qty)
                entry = info.setdefault(key, [item["공장품목코드"].strip(), "", set()])
                entry[1] = entry[1] or clean_spec(item.get("사양코드", ""))
                if doc["종류"] == FCI:
                    entry[2].add(_price(item.get("단가"), style))
        broken = ""
        orders = list(dict.fromkeys(doc.get("공장주문번호", "").strip() for _, doc in group if doc.get("공장주문번호", "").strip()))
        if sums[FCI] and sums[FDN] and sums[FCI] != sums[FDN]:
            broken = "공장 CI 와 DN 의 수량이 다름"
            problems.append(Problem(what, "공장 CI 와 DN 의 수량이 다릅니다(" + ", ".join(rel for rel, _ in group) + "). 잘못 읽었는지 서류를 다시 "
                                    "보세요. 이 출하는 넣지 않았습니다"))
        elif len({squash(o) for o in orders}) > 1:
            broken = "공장 주문번호가 여럿"
            problems.append(Problem(what, f"같은 공장 번호의 서류에 공장 주문번호가 여럿입니다({', '.join(orders)}). 이 출하는 넣지 않았습니다"))
            orders = []
        qtys = sums[FDN] or sums[FCI]

        def first(key: str, kind: str) -> str:
            return next((doc.get(key, "").strip() for _, doc in group if doc["종류"] == kind and doc.get(key, "").strip()), "")
        lines = [ShipLine(info[key][0], qty, info[key][1], next(iter(info[key][2])) if len(info[key][2]) == 1 else None)
                 for key, qty in qtys.items()]
        alt = [ShipLine(info[key][0], qty) for key, qty in sums[FCI].items()] if broken and sums[FDN] and sums[FCI] else None
        shipments.append(Shipment(number_text, orders[0] if orders else "", first("공장주문일", FCI) or first("공장주문일", FDN),
                                  first("날짜", FDN) or first("날짜", FCI), lines, broken, alt))
    return pos, shipments, cidns, problems


__all__ = ["READ", "UNREAD", "SKIP", "KINDS", "check", "load", "build", "show"]
