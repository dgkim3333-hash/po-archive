"""읽은 내용 파일(JSON): 모양 검사와 짝 맞추기에 쓸 모양으로 바꾸기.

Claude 가 서류 하나를 읽어 적은 파일이다. 숫자 · 코드는 서류의 글자 그대로 적혀 있고, 여기서 정확히 읽을 수 있는지 본다.
검사를 통과한 파일은 뒤에서 죽지 않아야 한다(사용자는 개발자가 아니다).
"""
import json
import re
from datetime import date
from decimal import Decimal
from pathlib import Path

from archive.keys import EU, US, NumberError, clean_spec, exact, item_code, number, po_key, show, squash
from archive.matching import Cidn, Po, PoLine, Problem, ShipLine, Shipment

READ, UNREAD, SKIP = "읽음", "읽지 못함", "해당 없음"
PO, FCI, FDN, CCI, CDN = "고객PO", "공장CI", "공장DN", "고객CI", "고객DN"
KINDS = (PO, FCI, FDN, CCI, CDN)
_DAY = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_LINE = re.compile(r"^[1-9][0-9]*$")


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
    if not value:
        return ""
    try:
        if not _DAY.match(value):
            raise ValueError
        date.fromisoformat(value)
    except ValueError:
        errors.append(f"{where} 의 '{key}' 값 '{value}' 는 YYYY-MM-DD 모양의 날짜가 아닙니다(서류에서 읽을 수 없으면 비워 두세요)")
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
    if not isinstance(state, str) or state not in (READ, UNREAD, SKIP):
        return [f"'읽기상태' 는 「{READ}」 · 「{UNREAD}」 · 「{SKIP}」 가운데 하나여야 합니다"]
    if name and body.get("지문") != name:
        errors.append(f"'지문' 이 파일 이름({name})과 다릅니다. next 가 알려 준 지문을 글자 그대로 적으세요")
    docs = body.get("서류", [])
    if not isinstance(docs, list):
        return errors + ["'서류' 는 [ ] 로 감싼 목록이어야 합니다"]
    why = body.get("읽지못한이유", "")
    if state == UNREAD and (not isinstance(why, str) or not why.strip()):
        errors.append("「읽지 못함」이면 '읽지못한이유' 를 글자로 적으세요")
    if state != READ:
        return errors
    if not docs:
        return errors + ["「읽음」인데 '서류' 가 비었습니다(읽을 서류가 아니면 「해당 없음」)"]
    for n, doc in enumerate(docs, start=1):
        kind = doc.get("종류") if isinstance(doc, dict) else None
        where = f"서류 {n}({kind})"
        if not isinstance(kind, str) or kind not in KINDS:
            errors.append(f"서류 {n} 의 '종류' 는 {' · '.join(KINDS)} 가운데 하나여야 합니다")
            continue
        style = doc.get("숫자표기", "")
        if not isinstance(style, str) or style not in (US, EU):
            errors.append(f"{where} 의 '숫자표기' 는 \"{US}\" 또는 \"{EU}\" 여야 합니다")
            continue
        items = doc.get("품목")
        if not isinstance(items, list) or not items:
            errors.append(f"{where} 에 '품목' 이 없습니다")
            continue
        if kind in (PO, CCI, CDN):
            po_no = _text(doc, "PO번호", errors, where)
            if po_no and not po_key(po_no):
                errors.append(f"{where} 의 'PO번호' 값 '{po_no}' 에 글자 · 숫자가 없습니다")
        if kind == PO:
            _day(doc, "발주일", errors, where)
            _text(doc, "고객명", errors, where, required=False)
        if kind in (CCI, CDN):
            _day(doc, "날짜", errors, where)
            _text(doc, "서류번호", errors, where, required=False)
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
                qty = number(item.get("수량"), style, f"{at} 의 수량")
                if kind == PO and qty == 0:
                    errors.append(f"{at} 의 수량이 0 입니다. 주문 수량을 서류에서 다시 보세요")
            except NumberError as e:
                errors.append(str(e))
            if kind in (FCI, FDN):
                _ascii(_text(item, "공장품목코드", errors, at), "공장품목코드", errors, at)
                _ascii(_text(item, "사양코드", errors, at, required=False), "사양코드", errors, at)
            else:
                _text(item, "고객품목코드", errors, at)
            if kind == PO:
                line = item.get("줄", "")
                if not isinstance(line, str) or (line.strip() and not _LINE.match(line.strip())):
                    errors.append(f"{at} 의 '줄' 값 '{line}' 가 1 이상의 숫자 글자가 아닙니다(서류에 줄 번호가 없으면 빈 글자로 두세요)")
    return errors


def load(path: Path) -> tuple["dict | None", list[str]]:
    """(내용, 고쳐야 할 곳들). 읽을 수 없으면 내용은 None."""
    try:
        body = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as e:
        return None, [f"파일을 읽을 수 없습니다(JSON 모양이 아님): {e}"]
    try:
        errors = check(body, Path(path).stem)
    except Exception as e:                                 # 생각하지 못한 모양 — 죽지 않고 고쳐야 할 곳으로 알린다
        errors = [f"모양을 알아볼 수 없습니다({type(e).__name__}). 읽는법.md 의 예시와 견줘 다시 쓰세요"]
    return (body if not errors else None), errors


def _price(text, style: str) -> "Decimal | None":
    """단가는 짝을 가릴 때만 쓴다. 읽을 수 없으면 없는 것으로 본다(서류 읽기를 막지 않는다)."""
    try:
        return number(text, style, "단가")
    except NumberError:
        return None


def _customer_docs(found: dict[tuple, dict[str, list[tuple[str, str, Cidn]]]]) -> list[Cidn]:
    """같은 PO · 같은 품목과 수량의 고객 CI/DN 들에서 출하 장 수를 정한다.

    같은 출하의 CI 와 DN 은 하나다(종류별로 세어 많은 쪽). 한 종류 안에서: 서류번호가 다르면 다른 출하, 같으면 사본. 번호가 없는 것은
    날짜가 같으면 사본. 번호 있는 것과 없는 것이 섞였는데 날짜로도 가려지지 않으면 사본인지 다른 출하인지 모른다(doubt).
    """
    out: list[Cidn] = []
    for kinds in found.values():
        best: list[Cidn] = []
        for copies in kinds.values():
            numbered: dict[str, Cidn] = {}
            plain: dict[str, Cidn] = {}
            for no, day, c in copies:
                (numbered.setdefault(squash(no), c) if no else plain.setdefault(day, c))
            dates = {c.date for c in numbered.values()}
            picked = list(numbered.values())
            doubt = ""
            for day, c in plain.items():
                if numbered and day and day in dates:
                    continue                           # 번호 있는 서류와 같은 날 — 그 사본
                if numbered or (not day and len(plain) > 1):
                    doubt = (f"같은 품목 · 수량의 고객 CI · DN 이 여러 장인데 서류번호나 날짜가 없는 것이 있어({c.source}) 사본인지 다른 출하인지 "
                             "알 수 없습니다")
                picked.append(c)
            for c in picked:
                c.doubt = c.doubt or doubt
            if len(picked) > len(best) or (doubt and len(picked) == len(best)):
                best = picked
        out.extend(best)
    return out


def build(files: list[tuple[str, dict]]) -> tuple[list[Po], list[Shipment], list[Cidn], list[Problem]]:
    """한 고객의 읽은 내용들(파일 경로, 내용)을 고객 PO · 공장 출하 · 고객 CI/DN 으로 묶는다. 수량 0 인 줄은 없는 것으로 본다."""
    pos: list[Po] = []
    problems: list[Problem] = []
    factory: dict[str, list[tuple[str, dict]]] = {}
    customer_docs: dict[tuple, dict[str, list[tuple[str, str, Cidn]]]] = {}
    for rel, body in files:
        for doc in body.get("서류", []):
            kind, style = doc["종류"], doc["숫자표기"]
            if kind == PO:
                lines = []
                for n, item in enumerate(doc["품목"], start=1):
                    no = str(item.get("줄", "") or "").strip()
                    lines.append(PoLine(int(no) if no else n, item["고객품목코드"].strip(), str(item.get("품명", "") or "").strip(),
                                        number(item["수량"], style, "수량"), _price(item.get("단가"), style)))
                if len({l.line for l in lines}) != len(lines):          # 줄 번호가 겹치면 차례대로 다시 센다
                    for n, l in enumerate(lines, start=1):
                        l.line = n
                pos.append(Po(doc["PO번호"].strip(), str(doc.get("발주일", "") or "").strip(), str(doc.get("고객명", "") or "").strip(), lines, rel))
            elif kind in (FCI, FDN):
                factory.setdefault(squash(doc["공장번호"]), []).append((rel, doc))
            else:
                lines = {}
                for item in doc["품목"]:
                    part = item["고객품목코드"].strip()
                    qty = number(item["수량"], style, "수량")
                    if qty == 0:
                        continue
                    lines[item_code(part)] = (part, exact(lambda: lines.get(item_code(part), (part, Decimal(0)))[1] + qty))
                if not lines:
                    continue
                day, no = str(doc.get("날짜", "") or "").strip(), str(doc.get("서류번호", "") or "").strip()
                one = Cidn(doc["PO번호"].strip(), day, list(lines.values()), rel, no or day)
                sig = (po_key(one.po_no), tuple(sorted((item_code(p), q) for p, q in one.lines)))
                customer_docs.setdefault(sig, {}).setdefault(kind, []).append((no, day, one))
    cidns = _customer_docs(customer_docs)

    shipments: list[Shipment] = []
    for group in factory.values():
        number_text = group[0][1]["공장번호"].strip()
        what = f"공장 번호 {number_text}"
        versions: dict[str, list[dict[str, Decimal]]] = {FCI: [], FDN: []}   # 종류마다 서로 다른 내용들(같은 내용의 사본은 하나로)
        info: dict[str, list] = {}
        for _, doc in group:
            style = doc["숫자표기"]
            sums: dict[str, Decimal] = {}
            for item in doc["품목"]:
                key = squash(item["공장품목코드"])
                qty = number(item["수량"], style, "수량")
                if qty == 0:
                    continue                           # 이번에 나가지 않은 품목(출하 0)
                sums[key] = exact(lambda: sums.get(key, Decimal(0)) + qty)
                entry = info.setdefault(key, [item["공장품목코드"].strip(), "", set()])
                entry[1] = entry[1] or clean_spec(item.get("사양코드", ""))
                if doc["종류"] == FCI:
                    entry[2].add(_price(item.get("단가"), style))
            if sums and sums not in versions[doc["종류"]]:
                versions[doc["종류"]].append(sums)
        if not versions[FCI] and not versions[FDN]:
            continue
        files_text = ", ".join(dict.fromkeys(rel for rel, _ in group))
        orders = list(dict.fromkeys(doc.get("공장주문번호", "").strip() for _, doc in group if doc.get("공장주문번호", "").strip()))
        broken, alt = "", None
        many = next((kind for kind in (FDN, FCI) if len(versions[kind]) > 1), "")
        if many:
            broken = f"같은 공장 번호의 {many} 가 여러 장인데 내용이 다름"
            problems.append(Problem(what, f"같은 공장 번호의 {many} 가 여러 장인데 내용이 다릅니다({files_text}). 사본이면 같아야 하고, 다른 출하면 번호가 "
                                    "달라야 합니다. 서류를 다시 보세요. 이 출하는 넣지 않았습니다"))
            qtys, alt = versions[many][0], versions[many][1]
        elif versions[FCI] and versions[FDN] and versions[FCI][0] != versions[FDN][0]:
            broken = "공장 CI 와 DN 의 수량이 다름"
            problems.append(Problem(what, f"공장 CI 와 DN 의 수량이 다릅니다({files_text}). 잘못 읽었는지 서류를 다시 보세요. 이 출하는 넣지 않았습니다"))
            qtys, alt = versions[FDN][0], versions[FCI][0]
        else:
            qtys = (versions[FDN] or versions[FCI])[0]
            if len({squash(o) for o in orders}) > 1:
                broken = "공장 PO 번호가 여럿"
                problems.append(Problem(what, f"같은 공장 번호의 서류에 공장 PO 번호가 여럿입니다({', '.join(orders)}). 이 출하는 넣지 않았습니다"))
                orders = []

        def first(key: str, kind: str) -> str:
            return next((doc.get(key, "").strip() for _, doc in group if doc["종류"] == kind and doc.get(key, "").strip()), "")
        lines = [ShipLine(info[key][0], qty, info[key][1], next(iter(info[key][2])) if len(info[key][2]) == 1 else None)
                 for key, qty in qtys.items()]
        other = [ShipLine(info[key][0], qty) for key, qty in alt.items()] if alt else None
        shipments.append(Shipment(number_text, orders[0] if orders else "", first("공장주문일", FCI) or first("공장주문일", FDN),
                                  first("날짜", FDN) or first("날짜", FCI), lines, broken, other))
    return pos, shipments, cidns, problems


__all__ = ["READ", "UNREAD", "SKIP", "KINDS", "check", "load", "build", "show"]
