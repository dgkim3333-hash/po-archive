"""짝 맞추기. 여기는 계산만 한다 — 파일을 읽거나 쓰지 않는다.

한 고객의 고객 PO · 공장 출하(공장 CI/DN 을 공장 번호로 묶은 것) · 고객 CI/DN 을 받아, PO 마다 줄별 출하 수량 · 공장 품목코드 ·
공장 주문번호를 정한다. 확실하지 않으면 넣지 않고 까닭을 돌려준다(틀린 짝이 들어가는 것보다 비워 두는 것이 낫다).

차례: ① 고객 CI/DN 의 수량들이 공장 출하와 꼭 같으면 그 고객 CI/DN 의 PO ⓪ 같은 공장 주문번호가 이미 어느 PO 에 맞춰졌으면 그 PO
② 둘 다 없으면 수량이 들어맞는 PO 가 하나뿐일 때만. 공장 서류가 없는 고객 CI/DN 은 출하 수량만 센다.
"""
from dataclasses import dataclass, field
from decimal import Decimal

from archive.keys import exact, item_code, po_key, show, squash

HOW_QTY = "수량"
HOW_PRICE = "단가 순서"


@dataclass
class PoLine:
    line: int
    part: str
    name: str
    qty: Decimal
    price: "Decimal | None" = None


@dataclass
class Po:
    po_no: str
    date: str
    customer: str
    lines: list[PoLine]
    source: str = ""


@dataclass
class ShipLine:
    code: str
    qty: Decimal
    spec: str = ""
    price: "Decimal | None" = None


@dataclass
class Shipment:
    number: str
    order: str
    order_date: str
    date: str
    lines: list[ShipLine]


@dataclass
class Cidn:
    po_no: str
    date: str
    lines: list[tuple[str, Decimal]]
    source: str = ""
    mark: str = ""                 # 같은 서류의 사본을 가리는 표시(서류 번호나 날짜)


@dataclass
class OutLine:
    line: int
    part: str
    name: str
    ordered: Decimal
    shipped: Decimal = Decimal(0)
    last_ship: str = ""
    factory: str = ""
    spec: str = ""
    how: str = ""
    seen_in: str = ""              # 그 공장 코드를 본 공장 번호


@dataclass
class OutPo:
    po_no: str
    date: str
    customer: str
    lines: list[OutLine]
    factory_order: str = ""
    notes: list[str] = field(default_factory=list)


@dataclass
class Problem:
    what: str
    why: str


def _assign(n_items: int, n_slots: int, ok, forced: "dict[int, int] | None" = None) -> "dict[int, int] | None":
    """품목마다 서로 다른 칸 하나(품목 번호 → 칸 번호). 없으면 None. 짝 맞추기(늘려 가는 길 찾기)라 수가 많아도 정확하다."""
    forced = forced or {}
    owner: dict[int, int] = {}

    def options(i: int) -> list[int]:
        if i in forced:
            return [forced[i]] if ok(i, forced[i]) else []
        return [s for s in range(n_slots) if ok(i, s)]

    def place(i: int, seen: set[int]) -> bool:
        for s in options(i):
            if s in seen:
                continue
            seen.add(s)
            if s not in owner or place(owner[s], seen):
                owner[s] = i
                return True
        return False

    for i in range(n_items):
        if not place(i, set()):
            return None
    return {i: s for s, i in owner.items()}


def pair(items: list[tuple[Decimal, "Decimal | None"]], slots: list[tuple[Decimal, "Decimal | None"]],
         whole: bool) -> "dict[int, tuple[int, str]] | None":
    """품목(수량, 단가)들을 칸(받을 수 있는 수량, 단가)들에 짝짓는다. 돌려주는 것: 품목 번호 → (칸 번호, 짝지은 까닭).

    whole 이면 수량이 꼭 같아야 하고, 아니면 칸의 수량 이하면 된다. 까닭: 「수량」(그 칸뿐) · 「단가 순서」 · 빈 글자(어느 것이
    어느 것인지는 모르지만 그 칸들이 모두 꼭 찬다 — 수량은 정해진다). 수량이 어느 칸에서 빠질지 정해지지 않으면 None.
    """
    def ok(i: int, s: int) -> bool:
        return items[i][0] == slots[s][0] if whole else items[i][0] <= slots[s][0]

    n, m = len(items), len(slots)
    if _assign(n, m, ok) is None:
        return None
    feasible = {i: [s for s in range(m) if ok(i, s) and _assign(n, m, ok, {i: s}) is not None] for i in range(n)}
    out: dict[int, tuple[int, str]] = {i: (can[0], HOW_QTY) for i, can in feasible.items() if len(can) == 1}
    loose = [i for i in range(n) if i not in out]
    if not loose:
        return out
    used = {s for s, _ in out.values()}
    spare = sorted({s for i in loose for s in feasible[i]} - used)
    if len(spare) != len(loose) or any(items[i][0] != slots[s][0] for i in loose for s in spare):
        return None                                        # 일부만 왔거나 칸이 남는다 — 어느 칸에서 빠질지 모른다
    mine, theirs = [items[i][1] for i in loose], [slots[s][1] for s in spare]
    priced = (all(p is not None for p in mine + theirs) and len(set(mine)) == len(mine) and len(set(theirs)) == len(theirs))
    if priced:
        a = sorted(loose, key=lambda i: items[i][1], reverse=True)
        b = sorted(spare, key=lambda s: slots[s][1], reverse=True)
        for i, s in zip(a, b):
            out[i] = (s, HOW_PRICE)
    else:
        for i, s in zip(loose, spare):
            out[i] = (s, "")
    return out


def _same_po(a: Po, b: Po) -> bool:
    return [(item_code(l.part), l.qty) for l in a.lines] == [(item_code(l.part), l.qty) for l in b.lines]


def _after(day: str, base: str) -> bool:
    """day 가 base 와 같거나 뒤인가. 하나라도 모르면 참(보지 않는다)."""
    return not day or not base or day[:10] >= base[:10]


def match(pos: list[Po], shipments: list[Shipment], cidns: list[Cidn]) -> tuple[list[OutPo], list[Problem]]:
    problems: list[Problem] = []
    blocked: dict[str, str] = {}                       # PO 열쇠 → 넣지 못하는 까닭(처음 것)

    def block(key: str, why: str) -> None:
        blocked.setdefault(key, why)

    # ---- 고객 PO ----
    by_key: dict[str, list[Po]] = {}
    for one in pos:
        by_key.setdefault(po_key(one.po_no), []).append(one)
    out: dict[str, OutPo] = {}
    price: dict[str, dict[int, "Decimal | None"]] = {}
    for key, group in by_key.items():
        first = group[0]
        if any(not _same_po(first, other) for other in group[1:]):
            problems.append(Problem(f"PO {first.po_no}", "같은 PO번호의 고객 PO 가 여러 개인데 내용이 다릅니다("
                                    + ", ".join(p.source for p in group) + "). 어느 것이 맞는지 알 수 없어 넣지 않았습니다"))
            continue
        codes = [item_code(l.part) for l in first.lines]
        twice = sorted({l.part for l in first.lines if codes.count(item_code(l.part)) > 1})
        if twice:
            problems.append(Problem(f"PO {first.po_no}", f"같은 품목({', '.join(twice)})이 두 줄 있어 출하 수량을 줄별로 나눌 수 없습니다. 넣지 않았습니다"))
            continue
        out[key] = OutPo(first.po_no, first.date, first.customer, [OutLine(l.line, l.part, l.name, l.qty) for l in first.lines])
        price[key] = {l.line: l.price for l in first.lines}

    def left(key: str) -> list[Decimal]:
        return [exact(lambda l=l: l.ordered - l.shipped) for l in out[key].lines]

    def take(key: str, at: int, qty: Decimal, day: str) -> None:
        line = out[key].lines[at]
        line.shipped = exact(lambda: line.shipped + qty)
        if day and day[:10] > line.last_ship:
            line.last_ship = day[:10]

    def learn(key: str, at: int, item: ShipLine, how: str, number: str) -> None:
        line = out[key].lines[at]
        if not line.factory:
            line.factory, line.spec, line.how, line.seen_in = item.code, item.spec, how, number
        elif squash(line.factory) != squash(item.code):
            out[key].notes.append(f"{line.part} 는 공장 번호 {line.seen_in} 에서는 {line.factory}, {number} 에서는 {item.code} 입니다. 먼저 것을 적었습니다")
        elif item.spec and not line.spec:
            line.spec = item.spec

    orders: dict[str, str] = {}                        # 공장 주문번호 열쇠 → PO 열쇠

    def note_order(key: str, s: Shipment) -> None:
        if not s.order:
            return
        orders.setdefault(squash(s.order), key)
        if not out[key].factory_order:
            out[key].factory_order = s.order
        elif squash(out[key].factory_order) != squash(s.order) and not any(s.order in n for n in out[key].notes):
            out[key].notes.append(f"공장 주문번호가 둘입니다: {out[key].factory_order} · {s.order}(공장 번호 {s.number}). 먼저 것을 적었습니다")

    # ---- 고객 CI · DN ----
    seen: set[tuple] = set()
    mine: dict[str, list[Cidn]] = {}                   # PO 열쇠 → 아직 공장 출하와 이어지지 않은 고객 CI/DN
    for c in cidns:
        sig = (po_key(c.po_no), c.date[:10], tuple(sorted((item_code(p), q) for p, q in c.lines)))
        if sig in seen:
            continue                                   # 같은 서류의 사본(CI 와 DN 이 따로 저장된 것 등)
        seen.add(sig)
        key = po_key(c.po_no)
        if key not in out:
            if key not in by_key:
                problems.append(Problem(f"고객 CI · DN {c.source}", f"PO {c.po_no} 의 고객 PO 가 이 고객 폴더에 없습니다. 넣지 않았습니다"))
            continue
        parts = {item_code(l.part): i for i, l in enumerate(out[key].lines)}
        stray = [p for p, _ in c.lines if item_code(p) not in parts]
        if stray or len({item_code(p) for p, _ in c.lines}) != len(c.lines):
            block(key, f"고객 CI · DN {c.source} 의 품목({', '.join(stray) or '같은 품목이 두 번'})이 고객 PO 와 맞지 않습니다")
            continue
        mine.setdefault(key, []).append(c)

    def apply_cidn(key: str, c: Cidn, s: "Shipment | None") -> bool:
        """고객 CI/DN 의 수량을 그 PO 에서 빼고, 공장 출하가 있으면 공장 품목을 고객 품목에 짝짓는다."""
        parts = {item_code(l.part): i for i, l in enumerate(out[key].lines)}
        rest = left(key)
        for part, qty in c.lines:
            if qty > rest[parts[item_code(part)]]:
                block(key, f"고객 CI · DN {c.source} 의 {part} 수량 {show(qty)} 이 남은 수량 {show(rest[parts[item_code(part)]])} 보다 많습니다"
                      "(주문 수량을 넘음 — 잘못 읽었거나 다른 PO 의 서류가 섞였습니다)")
                return False
        day = (s.date if s is not None and s.date else c.date)
        for part, qty in c.lines:
            take(key, parts[item_code(part)], qty, day)
        if s is None:
            return True
        note_order(key, s)
        at_line = [parts[item_code(part)] for part, _ in c.lines]
        known = {squash(out[key].lines[j].factory): n for n, j in enumerate(at_line) if out[key].lines[j].factory}
        fixed = {i: known[squash(item.code)] for i, item in enumerate(s.lines)
                 if squash(item.code) in known and c.lines[known[squash(item.code)]][1] == item.qty}
        rest_items = [i for i in range(len(s.lines)) if i not in fixed]
        rest_slots = [n for n in range(len(c.lines)) if n not in fixed.values()]
        got = pair([(s.lines[i].qty, s.lines[i].price) for i in rest_items],
                   [(c.lines[n][1], price[key][out[key].lines[at_line[n]].line]) for n in rest_slots], whole=True) or {}
        unknown = []
        for i, item in enumerate(s.lines):
            if i in fixed:
                learn(key, at_line[fixed[i]], item, HOW_QTY, s.number)
                continue
            at, how = got.get(rest_items.index(i), (None, ""))
            if at is not None and how:
                learn(key, at_line[rest_slots[at]], item, how, s.number)
            else:
                unknown.append(item.code)
        if unknown:
            out[key].notes.append(f"공장 번호 {s.number}: 수량이 같아 어느 품목인지 가릴 수 없는 공장 품목코드는 넣지 않았습니다({', '.join(unknown)})")
        return True

    # ---- 공장 출하 ----
    todo = sorted(shipments, key=lambda s: (s.date or s.order_date or "", s.number))
    waiting: list[Shipment] = []
    for s in todo:                                     # ① 고객 CI/DN 과 수량들이 꼭 같은 출하
        sig = sorted(l.qty for l in s.lines)
        found = [(key, c) for key, group in mine.items() for c in group if sorted(q for _, q in c.lines) == sig and key not in blocked]
        keys = list(dict.fromkeys(key for key, _ in found))
        if len(keys) > 1 and s.order and squash(s.order) in orders and orders[squash(s.order)] in keys:
            keys = [orders[squash(s.order)]]
        if len(keys) == 1:
            key = keys[0]
            c = sorted((c for k, c in found if k == key), key=lambda c: c.date)[0]
            mine[key].remove(c)
            apply_cidn(key, c, s)
        elif len(keys) > 1:
            names = ", ".join(out[k].po_no for k in keys)
            problems.append(Problem(f"공장 번호 {s.number}", f"수량이 같은 고객 CI · DN 이 여러 PO 에 있습니다({names}). 어느 PO 의 출하인지 알 수 없어 넣지 않았습니다"))
            for k in keys:
                block(k, f"공장 번호 {s.number} 가 이 PO 의 출하일 수 있어 출하 수량을 확정할 수 없습니다(후보 PO 가 여럿: {names})")
        else:
            waiting.append(s)

    lone = {key for key, group in mine.items() if group}   # 공장 출하와 이어지지 않은 고객 CI/DN 이 있는 PO(아래에서 수량만 센다)

    def fits(key: str, s: Shipment) -> "list[tuple[int, str]] | None":
        """출하의 품목마다 (PO 의 줄 번호 자리, 짝지은 까닭). 그 줄에 이미 적힌 공장 코드는 그 줄이다. 들어맞지 않으면 None."""
        rest, lines = left(key), out[key].lines
        known = {squash(l.factory): j for j, l in enumerate(lines) if l.factory}
        res: "list[tuple[int, str] | None]" = [None] * len(s.lines)
        used: set[int] = set()
        for i, item in enumerate(s.lines):
            j = known.get(squash(item.code))
            if j is not None:
                if item.qty > rest[j] or j in used:
                    return None
                res[i] = (j, HOW_QTY)
                used.add(j)
        others = [i for i in range(len(s.lines)) if res[i] is None]
        open_at = [j for j in range(len(lines)) if rest[j] > 0 and j not in used]
        got = pair([(s.lines[i].qty, s.lines[i].price) for i in others], [(rest[j], price[key][lines[j].line]) for j in open_at],
                   whole=False)
        if got is None:
            return None
        for n, i in enumerate(others):
            res[i] = (open_at[got[n][0]], got[n][1])
        return res

    def apply_fit(key: str, s: Shipment, got: "list[tuple[int, str]]") -> None:
        unknown = []
        for i, item in enumerate(s.lines):
            at, how = got[i]
            take(key, at, item.qty, s.date)
            if how:
                learn(key, at, item, how, s.number)
            else:
                unknown.append(item.code)
        note_order(key, s)
        if unknown:
            out[key].notes.append(f"공장 번호 {s.number}: 수량이 같아 어느 품목인지 가릴 수 없는 공장 품목코드는 넣지 않았습니다({', '.join(unknown)})")

    for s in waiting:
        what = f"공장 번호 {s.number}"
        known = orders.get(squash(s.order)) if s.order else None
        if known is not None:                          # ⓪ 같은 공장 주문번호가 이미 맞춰진 PO
            candidates = [known]
        else:                                          # ② 수량이 들어맞는 PO 가 하나뿐일 때만
            candidates = [key for key in out if key not in blocked and _after(s.order_date or s.date, out[key].date)
                          and (not out[key].factory_order or not s.order) and fits(key, s) is not None]
        if not candidates:
            problems.append(Problem(what, "이 고객의 고객 PO 가운데 수량이 맞는 PO 가 없습니다(고객 PO 가 폴더에 없거나, 수량이 같은 줄 가운데 "
                                    "일부만 왔거나, 잘못 읽었을 수 있습니다). 넣지 않았습니다"))
            continue
        if len(candidates) > 1:
            names = ", ".join(out[k].po_no for k in candidates)
            problems.append(Problem(what, f"수량이 맞는 PO 가 여럿입니다({names}). 고객 CI · DN 이 없어 어느 PO 의 출하인지 알 수 없습니다. 넣지 않았습니다"))
            for k in candidates:
                block(k, f"{what} 가 이 PO 의 출하일 수 있어 출하 수량을 확정할 수 없습니다(후보 PO 가 여럿: {names})")
            continue
        key = candidates[0]
        if key in blocked:
            continue
        if key in lone:
            block(key, f"{what} 와 이 PO 의 고객 CI · DN 의 수량이 달라 같은 출하인지 알 수 없습니다(더하면 두 번 셀 수 있습니다)")
            problems.append(Problem(what, f"PO {out[key].po_no} 의 고객 CI · DN 과 수량이 달라 같은 출하인지 알 수 없습니다. 넣지 않았습니다"))
            continue
        got = fits(key, s)
        if got is None:
            block(key, f"{what}(공장 주문번호 {s.order})의 수량이 이 PO 의 남은 수량에 들어맞지 않습니다(주문 수량을 넘거나, 수량이 같은 줄 가운데 일부만 옴)")
            problems.append(Problem(what, f"PO {out[key].po_no} 의 남은 수량에 들어맞지 않습니다. 넣지 않았습니다"))
            continue
        apply_fit(key, s, got)

    for key, group in mine.items():                    # 공장 서류가 없는 고객 CI/DN: 출하 수량만 센다
        for c in sorted(group, key=lambda c: c.date):
            if key not in blocked:
                apply_cidn(key, c, None)

    for key, why in blocked.items():
        problems.append(Problem(f"PO {out[key].po_no}", why + ". 이 PO 는 넣지 않았습니다"))
    done = [one for key, one in out.items() if key not in blocked]
    return done, problems
