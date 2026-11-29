"""짝 맞추기. 여기는 계산만 한다 — 파일을 읽거나 쓰지 않는다.

한 고객의 고객 PO · 공장 출하(공장 CI/DN 을 공장 번호로 묶은 것) · 고객 CI/DN 을 받아, PO 마다 줄별 출하 수량 · 공장 품목코드 ·
공장 주문번호를 정한다. 확실하지 않으면 넣지 않고 까닭을 돌려준다(틀린 짝이 들어가는 것보다 비워 두는 것이 낫다).

차례: ① 고객 CI/DN 의 수량들이 공장 출하와 꼭 같으면 그 고객 CI/DN 의 PO ⓪ 같은 공장 주문번호가 이미 어느 PO 에 맞춰졌으면 그 PO
② 둘 다 없으면 수량이 들어맞는 PO 가 하나뿐일 때만. 공장 서류가 없는 고객 CI/DN 은 출하 수량만 센다.
"""
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal

from archive.keys import exact, item_code, po_key, show, squash

HOW_QTY = "수량"
HOW_PRICE = "단가 순서"
# 고객 CI/DN 의 날짜가 공장 출하 날짜보다 이만큼 앞이거나 이만큼 뒤면 같은 출하로 보지 않는다(둘 다 날짜가 있을 때).
# 좁게 잡으면 덜 넣고(못 넣음으로 남는다), 넓게 잡으면 다른 출하를 같은 것으로 볼 수 있다 — 실제 서류를 보고 고칠 값이다
DAYS_BEFORE, DAYS_AFTER = 7, 60
# 단가 순서로 짝지으려면 이웃한 단가가 이 배수 넘게 차이 나야 한다(고객 단가 = 공장 단가 × 환율 × 마크업이라, 비슷한 단가는 순서가 뒤집힐 수 있다)
RATIO = Decimal("1.5")
BIG = 2500                                                   # 품목 수 × 줄 수가 이보다 크면 줄 가리기를 하지 않는다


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
    broken: str = ""               # 이 출하를 쓸 수 없는 까닭(공장 CI 와 DN 의 수량이 다름 등). 비면 쓸 수 있다
    alt: "list[ShipLine] | None" = None   # 쓸 수 없는 출하의 다른 서류 쪽 수량(어느 PO 의 것일 수 있는지 볼 때만)


@dataclass
class Cidn:
    po_no: str
    date: str
    lines: list[tuple[str, Decimal]]
    source: str = ""
    mark: str = ""                 # 같은 서류의 사본을 가리는 표시(서류 번호나 날짜)
    doubt: str = ""                # 사본인지 다른 출하인지 알 수 없는 까닭. 비면 의심 없음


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
    po: str = ""                   # 넣지 못한 PO 면 그 PO번호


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
    if n * m > BIG:
        return None                                        # 품목이 아주 많은 PO: 오래 걸리므로 가리지 않는다(못 넣음으로 남는다)
    if _assign(n, m, ok) is None:
        return None
    feasible = {i: [s for s in range(m) if ok(i, s) and _assign(n, m, ok, {i: s}) is not None] for i in range(n)}
    out: dict[int, tuple[int, str]] = {i: (can[0], HOW_QTY) for i, can in feasible.items() if len(can) == 1}
    loose = [i for i in range(n) if i not in out]
    if not loose:
        return out
    used = {s for s, _ in out.values()}
    spare = sorted({s for i in loose for s in feasible[i]} - used)
    if len(spare) != len(loose):
        return None                                        # 칸이 남는다 — 어느 칸에서 빠질지 모른다
    mine, theirs = [items[i][1] for i in loose], [slots[s][1] for s in spare]
    if _clear(mine) and _clear(theirs):                    # 단가 차이가 뚜렷하면 비싼 것끼리 · 싼 것끼리
        a = sorted(loose, key=lambda i: items[i][1], reverse=True)
        b = sorted(spare, key=lambda s: slots[s][1], reverse=True)
        if all(ok(i, s) for i, s in zip(a, b)):
            for i, s in zip(a, b):
                out[i] = (s, HOW_PRICE)
            return out
    if any(items[i][0] != slots[s][0] for i in loose for s in spare):
        return None                                        # 일부만 왔는데 단가로도 못 가린다 — 어느 칸에서 빠질지 모른다
    for i, s in zip(loose, spare):
        out[i] = (s, "")
    return out


def _clear(prices: list) -> bool:
    """단가들이 모두 있고, 크기 순으로 놓았을 때 이웃끼리 RATIO 배 넘게 차이 나는가(마크업이 품목마다 달라도 순서가 뒤집히지 않을 만큼)."""
    if any(p is None or p <= 0 for p in prices):
        return False
    ordered = sorted(prices, reverse=True)
    return all(high >= low * RATIO for high, low in zip(ordered, ordered[1:]))


def _same_po(a: Po, b: Po) -> bool:
    return [(item_code(l.part), l.qty) for l in a.lines] == [(item_code(l.part), l.qty) for l in b.lines]


def _near(cidn_day: str, ship_day: str) -> bool:
    """고객 CI/DN 날짜가 공장 출하 날짜 가까이인가. 하나라도 모르면 참(보지 않는다)."""
    try:
        gap = (date.fromisoformat(cidn_day[:10]) - date.fromisoformat(ship_day[:10])).days
    except ValueError:
        return True
    return -DAYS_BEFORE <= gap <= DAYS_AFTER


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
        # 넣지 못하는 PO 도 표에는 올려 둔다 — 출하가 그 PO 의 것일 수 있어, 다른 PO 에 잘못 붙이지 않으려면 후보로 세어야 한다
        if any(not _same_po(first, other) for other in group[1:]):
            block(key, "같은 PO번호의 고객 PO 가 여러 개인데 내용이 다릅니다(" + ", ".join(p.source for p in group)
                  + "). 어느 것이 맞는지 알 수 없습니다")
        codes = [item_code(l.part) for l in first.lines]
        twice = sorted({l.part for l in first.lines if codes.count(item_code(l.part)) > 1})
        if twice:
            block(key, f"같은 품목({', '.join(twice)})이 두 줄 있어 출하 수량을 줄별로 나눌 수 없습니다")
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
        elif squash(out[key].factory_order) != squash(s.order):
            block(key, f"이 PO 에 맞춰진 공장 서류의 공장 주문번호가 둘입니다({out[key].factory_order} · {s.order}, 공장 번호 {s.number}). "
                  "다른 PO 의 출하가 섞였을 수 있습니다")

    # ---- 고객 CI · DN ----
    seen: set[tuple] = set()
    mine: dict[str, list[Cidn]] = {}                   # PO 열쇠 → 아직 공장 출하와 이어지지 않은 고객 CI/DN
    for c in cidns:
        sig = (po_key(c.po_no), c.mark or c.date[:10], tuple(sorted((item_code(p), q) for p, q in c.lines)))
        if sig in seen:
            continue                                   # 같은 서류의 사본(서류 번호 · 날짜가 같다)
        seen.add(sig)
        key = po_key(c.po_no)
        if key not in out:
            problems.append(Problem(f"고객 CI · DN {c.source}", f"PO {c.po_no} 의 고객 PO 가 이 고객 폴더에 없습니다. 넣지 않았습니다"))
            for other, one in out.items():             # PO번호를 잘못 읽었을 수 있다: 품목 · 수량이 들어가는 PO 는 출하 수량을 모른다
                have = {item_code(l.part): l.ordered for l in one.lines}
                if all(item_code(p) in have and q <= have[item_code(p)] for p, q in c.lines):
                    block(other, f"고객 CI · DN {c.source} 의 PO번호({c.po_no})가 이 PO 를 다르게 적었거나 잘못 읽은 것일 수 있어 출하 수량을 "
                          "확정할 수 없습니다")
            continue
        if c.doubt:
            block(key, c.doubt)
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
    torn: dict[int, list[str]] = {}                    # 고객 CI/DN 을 두고 다른 출하와 겹쳐 정하지 못한 출하 → 그 고객 CI/DN 의 PO 들

    def lines_of(c: Cidn) -> tuple:
        return tuple(sorted((item_code(p), q) for p, q in c.lines))

    def cand(s: Shipment) -> list[tuple[str, Cidn]]:
        """그 출하와 수량들이 꼭 같고 날짜가 맞는, 아직 이어지지 않은 고객 CI/DN 들(PO 열쇠, 서류)."""
        sigs = [sorted(l.qty for l in lines) for lines in (s.lines, s.alt) if lines]
        return [(key, c) for key, group in mine.items() for c in group
                if sorted(q for _, q in c.lines) in sigs and key not in blocked and _after(s.order_date, out[key].date)
                and _near(c.date, s.date)]

    open_ships = list(todo)                            # 쓸 수 없는 출하(broken)도 함께 겨룬다 — 이어지면 수량만 고객 CI/DN 으로 센다

    moved = True
    while moved:                                       # ① 고객 CI/DN 과 수량들이 꼭 같은 출하. 겹치지 않는 것부터 잇는다
        moved = False
        for s in list(open_ships):
            found = cand(s)
            if not found:
                continue
            told = orders.get(squash(s.order)) if s.order else None
            if told is not None and any(key == told for key, _ in found):
                found = [(key, c) for key, c in found if key == told]
            keys = list(dict.fromkeys(key for key, _ in found))
            if len(keys) != 1:
                continue
            key = keys[0]
            if told is not None and told != key:
                names = f"{out[told].po_no}, {out[key].po_no}"
                problems.append(Problem(f"공장 번호 {s.number}", f"공장 주문번호 {s.order} 는 PO {out[told].po_no} 의 것인데 수량이 같은 고객 CI · DN 은 "
                                        f"PO {out[key].po_no} 의 것입니다. 어느 PO 의 출하인지 알 수 없어 넣지 않았습니다"))
                for k in (told, key):
                    block(k, f"공장 번호 {s.number} 가 이 PO 의 출하일 수 있어 출하 수량을 확정할 수 없습니다(후보 PO 가 여럿: {names})")
                open_ships.remove(s)
                moved = True
                continue
            same = [c for _, c in found]
            rivals = [t for t in open_ships if t is not s and any(c in same for _, c in cand(t))]
            if rivals and told != key:
                # 같은 고객 CI/DN 을 두고 다른 출하와 겹친다. 겹친 출하들이 모두 이 서류들만 볼 수 있고 장 수가 모자라지 않을 때만 잇는다
                group = [s] + rivals
                if len(group) > len(same) or any(c not in same for t in rivals for _, c in cand(t)):
                    continue
            if s.broken:
                c = sorted(same, key=lambda c: c.date)[0]
                mine[key].remove(c)
                apply_cidn(key, c, None)               # 수량은 고객 CI/DN 이 말해 준다. 공장 코드 · 공장 주문번호는 넣지 않는다
            elif len({lines_of(c) for c in same}) > 1:
                # 수량은 같은데 품목이 다른 고객 CI/DN 이 여럿: 수량은 고객 CI/DN 이 세고 공장 코드는 넣지 않는다
                note_order(key, s)
                out[key].notes.append(f"공장 번호 {s.number}: 수량이 같은 고객 CI · DN 이 여럿이라 어느 품목인지 가릴 수 없어 공장 품목코드는 넣지 않았습니다")
            else:
                c = sorted(same, key=lambda c: c.date)[0]
                mine[key].remove(c)
                apply_cidn(key, c, s)
            open_ships.remove(s)
            moved = True
    for s in open_ships:                               # 남은 것: 이어질 고객 CI/DN 이 없거나, 겹쳐서 정하지 못했다
        keys = list(dict.fromkeys(key for key, _ in cand(s)))
        if keys:
            torn[id(s)] = keys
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

    def could(s: Shipment) -> list[str]:
        """그 출하가 속할 수 있는 PO 들: 날짜 순서가 맞고, 다른 공장 주문번호가 적히지 않았고, 품목마다 남은 수량이 있는 서로 다른 줄에
        들어간다(어느 줄인지 가려지지 않아도). 넣지 못하게 된 PO 도 센다 — 그 PO 의 것일 수 있다."""
        keys = []
        for key in out:
            if not _after(s.order_date or s.date, out[key].date):
                continue
            if out[key].factory_order and s.order and squash(out[key].factory_order) != squash(s.order):
                continue
            rest = [r for r in left(key) if r > 0]
            for lines in (s.lines, s.alt):
                if lines and _assign(len(lines), len(rest), lambda i, j, lines=lines: lines[i].qty <= rest[j]) is not None:
                    keys.append(key)
                    break
        return keys

    # 같은 공장 주문번호의 출하는 한 묶음으로 본다(한 주문을 품목별로 나눠 출하하면 하나씩은 어느 줄인지 모른다 — 실제 서류의 모양)
    together: dict[str, list[Shipment]] = {}
    pending: list[Shipment] = []
    for s in waiting:
        if s.broken or id(s) in torn or not s.order:
            pending.append(s)
        else:
            together.setdefault(squash(s.order), []).append(s)
    for group in together.values():
        if len(group) == 1:
            pending.append(group[0])
            continue
        merged: dict[str, ShipLine] = {}
        for s in group:
            for l in s.lines:
                have = merged.get(squash(l.code))
                if have is None:
                    merged[squash(l.code)] = ShipLine(l.code, l.qty, l.spec, l.price)
                else:
                    have.qty = exact(lambda have=have, l=l: have.qty + l.qty)
                    have.spec = have.spec or l.spec
                    if have.price != l.price:
                        have.price = None
        days = [s.date for s in group if s.date]
        firsts = [s.order_date for s in group if s.order_date]
        pending.append(Shipment(" · ".join(s.number for s in group), group[0].order, min(firsts) if firsts else "",
                                max(days) if days else "", list(merged.values())))
    pending.sort(key=lambda s: (s.date or s.order_date or "", s.number))
    while pending:
        s = next((x for x in pending if x.order and squash(x.order) in orders), pending[0])   # 공장 주문번호로 정해지는 것부터
        pending.remove(s)
        what = f"공장 번호 {s.number}"
        known = orders.get(squash(s.order)) if s.order else None
        candidates = [known] if known is not None else could(s)   # ⓪ 같은 공장 주문번호의 PO, 아니면 ② 들어갈 수 있는 PO
        names = ", ".join(out[k].po_no for k in candidates)
        if s.broken:
            for k in dict.fromkeys(torn.get(id(s), []) + candidates):
                block(k, f"{what}({s.broken})가 이 PO 의 출하일 수 있어 출하 수량을 확정할 수 없습니다")
            continue
        if id(s) in torn:
            both = list(dict.fromkeys(torn[id(s)] + candidates))
            names = ", ".join(out[k].po_no for k in both)
            problems.append(Problem(what, f"수량이 같은 출하 · 고객 CI · DN 이 여럿이라 어느 것과 같은 출하인지 알 수 없습니다(걸린 PO: {names}). 넣지 않았습니다"))
            for k in both:
                block(k, f"{what} 가 이 PO 의 출하일 수 있어 출하 수량을 확정할 수 없습니다(수량이 같은 출하 · 고객 CI · DN 이 여럿)")
            continue
        if not candidates:
            problems.append(Problem(what, "이 고객의 고객 PO 가운데 수량이 맞는 PO 가 없습니다(고객 PO 가 폴더에 없거나 잘못 읽었을 수 있습니다). "
                                    "넣지 않았습니다"))
            continue
        if len(candidates) > 1:
            problems.append(Problem(what, f"수량이 맞는 PO 가 여럿입니다({names}). 고객 CI · DN 이 없어 어느 PO 의 출하인지 알 수 없습니다. 넣지 않았습니다"))
            for k in candidates:
                block(k, f"{what} 가 이 PO 의 출하일 수 있어 출하 수량을 확정할 수 없습니다(후보 PO 가 여럿: {names})")
            continue
        key = candidates[0]
        if key in blocked:
            problems.append(Problem(what, f"PO {out[key].po_no} 의 출하로 보이지만 그 PO 를 넣지 못해 이 출하도 넣지 않았습니다"))
            continue
        if key in lone:
            block(key, f"{what} 와 이 PO 의 고객 CI · DN 의 수량이 달라 같은 출하인지 알 수 없습니다(더하면 두 번 셀 수 있습니다)")
            problems.append(Problem(what, f"PO {out[key].po_no} 의 고객 CI · DN 과 수량이 달라 같은 출하인지 알 수 없습니다. 넣지 않았습니다"))
            continue
        got = fits(key, s)
        if got is None:
            block(key, f"{what} 의 수량이 이 PO 의 남은 수량에 들어맞지 않거나, 수량이 같은 줄 가운데 일부만 와서 어느 줄인지 알 수 없습니다")
            problems.append(Problem(what, f"PO {out[key].po_no} 의 어느 줄인지 정할 수 없습니다. 넣지 않았습니다"))
            continue
        apply_fit(key, s, got)

    for key, group in mine.items():                    # 공장 서류가 없는 고객 CI/DN: 출하 수량만 센다
        for c in sorted(group, key=lambda c: c.date):
            if key not in blocked:
                apply_cidn(key, c, None)

    for key, why in blocked.items():
        problems.append(Problem(f"PO {out[key].po_no}", why + ". 이 PO 는 넣지 않았습니다", out[key].po_no))
    done = [one for key, one in out.items() if key not in blocked]
    return done, problems
