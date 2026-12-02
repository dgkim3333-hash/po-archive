"""한 고객의 읽은 내용을 맞춰 두 파일(PO누적 · 공장코드)에 넣는다. 확실한 것만 넣고, 못 넣은 것은 까닭과 함께 남긴다.

쓰는 차례: (잠김을 먼저 모두 본다) PO누적 → 기록 → 공장코드 → 못넣음 → 넣음. 기록을 공장코드보다 먼저 쓰는 것은, 공장코드를 쓰다
멈춰도 「이 프로그램이 넣은 PO」라는 것이 남게 하려는 것이다.
"""
import hashlib
import io
from dataclasses import replace
from datetime import date, datetime
from pathlib import Path

import openpyxl

from archive import docs
from archive.codes import CODE_FILE, add_codes, load_codes
from archive.keys import exact, item_code, item_from, po_key, show, squash
from archive.ledger import DONE, FILE, OPEN, Row, ledger_path, read_ledger, write_ledger
from archive.matching import OutPo, Problem, match
from archive.store import TOP, StoreError, backup_copy, is_locked, listed, read_csv, read_path, work_dir, write_csv

LOG_FILE, LOG_COLUMNS = "기록.csv", ["일시", "고객", "PO번호", "줄", "고객 품목코드", "공장 품목코드", "주문 수량", "출하 수량", "공장 주문번호", "한 일", "마지막 출하"]
LEFT_FILE, LEFT_COLUMNS = "못넣음.csv", ["고객", "무엇", "까닭", "일시"]
DONE_FILE, DONE_COLUMNS = "넣음.csv", ["고객", "일시", "파일 수", "읽은 내용"]
NEW, CHANGED, FILLED, REMOVED = "새 줄", "새 서류대로 고침", "빈 칸 채움", "뺌"
DIFFERENT = "표와 다름"


def customer_files(data: Path, customer: str):
    """그 고객의 파일들을 (읽음 · 아직 · 고쳐야 함 · 읽지 못함)으로 나눈다. 바이트까지 같은 사본(지문이 같음)은 한 번만 센다."""
    ready, unread, bad, unreadable = [], [], [], []
    seen: set[str] = set()
    for row in listed(data, customer):
        path = read_path(data, row["지문"])
        if not path.exists():
            unread.append(row)
            continue
        body, errors = docs.load(path)
        if errors:
            bad.append((row["경로"], errors))
        elif row["지문"] in seen:
            continue
        elif body["읽기상태"] == docs.UNREAD:
            unreadable.append((row["경로"], str(body.get("읽지못한이유", ""))))
        elif body["읽기상태"] == docs.READ:
            ready.append((row["경로"], body))
        seen.add(row["지문"])
    return ready, unread, bad, unreadable


def readings_mark(data: Path, customer: str) -> str:
    """그 고객의 읽은 내용 파일들의 지문(읽은 내용을 고쳤는지 볼 때)."""
    digest = hashlib.sha256()
    for row in sorted(listed(data, customer), key=lambda r: r["지문"]):
        path = read_path(data, row["지문"])
        digest.update(row["지문"].encode())
        if path.exists():
            digest.update(path.read_bytes())
    return digest.hexdigest()[:16]


def short_name(data: Path, customer: str, names: list[str]) -> tuple[str, bool]:
    """PO누적의 고객 칸: (고객표에 맞는 약칭이 있으면 약칭 · 없으면 고객 폴더 이름, 고객표가 있는데 맞는 약칭이 없었는가)."""
    path = Path(data) / "고객표.xlsx"
    if not path.exists():
        return customer, False
    try:
        wb = openpyxl.load_workbook(io.BytesIO(path.read_bytes()), data_only=True)
        rows = list(wb.worksheets[0].iter_rows(values_only=True))
        wb.close()
    except Exception:
        return customer, False
    header = [str(v).strip() if v is not None else "" for v in (rows[0] if rows else [])]
    if "약칭" not in header or "고객명에 들어가는 글자" not in header:
        return customer, False
    short_at, key_at = header.index("약칭"), header.index("고객명에 들어가는 글자")
    best = ("", "")
    for row in rows[1:]:
        short = str(row[short_at] or "").strip() if short_at < len(row) else ""
        word = str(row[key_at] or "").strip() if key_at < len(row) else ""
        if short and word and any(squash(word) in squash(name) for name in [customer, *names] if name) and len(word) > len(best[0]):
            best = (word, short)
    return (best[1] or customer), not best[1]


def _po_date(text: str):
    try:
        return date.fromisoformat(text[:10])
    except ValueError:
        return text or None


def _rows(out: OutPo, customer: str) -> list[Row]:
    rows = []
    for l in out.lines:
        left = exact(lambda l=l: l.ordered - l.shipped)
        rows.append(Row(out.po_no, customer, _po_date(out.date), l.line, l.part, l.factory, l.spec, l.ordered, l.shipped, left, "",
                        out.factory_order, "", l.last_ship, DONE if left <= 0 else OPEN))
    return rows


def owners(log: list[dict]) -> dict[str, str]:
    """이 프로그램이 넣어 지금도 PO누적에 두고 있는 PO: PO 열쇠 → 고객 폴더."""
    mine: dict[str, str] = {}
    for r in log:
        key = po_key(r.get("PO번호", ""))
        if r.get("한 일") == NEW:
            mine[key] = r.get("고객", "")
        elif r.get("한 일") == REMOVED:
            mine.pop(key, None)
    return mine


def _table_items(path: Path) -> dict[str, str]:
    """공장코드 파일의 품목코드 열쇠 → 적혀 있는 Item(빈 칸은 빼고). 읽지 못하면 빈 표."""
    import io

    import openpyxl

    from archive.names import ITEM, ITEM_CODE, canon
    try:
        wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), data_only=True)
    except Exception:
        return {}
    try:
        rows = list(wb.worksheets[0].iter_rows(values_only=True))
    finally:
        wb.close()
    header = [canon(v) for v in (rows[0] if rows else [])]
    if ITEM not in header or ITEM_CODE not in header:
        return {}
    a, b = header.index(ITEM), header.index(ITEM_CODE)
    return {item_code(row[b]): str(row[a]).strip() for row in rows[1:]
            if len(row) > max(a, b) and row[a] not in (None, "") and row[b] not in (None, "")}


def apply_customer(data: Path, customer: str, now: datetime) -> list[str]:
    """그 고객의 읽은 내용을 두 파일에 넣고, 화면에 보일 줄들을 돌려준다."""
    data = Path(data)
    if customer == TOP:
        return [f"{TOP}: 보관 폴더 바로 아래의 파일 {len(listed(data, customer))}개는 고객 폴더 안에 있지 않아 어느 고객의 것인지 알 수 없습니다. "
                "넣지 않았습니다(고객 폴더로 옮긴 뒤 다시 조사하세요)"]
    ready, unread, bad, unreadable = customer_files(data, customer)
    if unread:
        return [f"{customer}: 아직 읽지 않은 파일이 {len(unread)}개 있습니다. 먼저 읽으세요(next \"{customer}\"). 아무것도 넣지 않았습니다"]
    if bad:
        lines = [f"{customer}: 고쳐야 할 읽은 내용 파일이 {len(bad)}개 있습니다. 아무것도 넣지 않았습니다"]
        return lines + [f"  {rel}: {'; '.join(errors[:3])}" for rel, errors in bad]
    pos, shipments, cidns, problems = docs.build(ready)
    done, more = match(pos, shipments, cidns)
    problems = problems + more + [Problem(f"파일 {rel}", f"읽지 못함: {why}") for rel, why in unreadable]
    work = work_dir(data)
    for path in (ledger_path(data), data / CODE_FILE, work / LOG_FILE, work / LEFT_FILE, work / DONE_FILE):
        if is_locked(path):
            raise StoreError(f"{path.name} 가 엑셀 등 다른 프로그램에 열려 있습니다. 닫고 다시 하세요(아무것도 넣지 않았습니다)")
    load_codes(data / CODE_FILE)                       # 표를 읽을 수 없으면 PO누적도 쓰기 전에 멈춘다

    log = read_csv(work / LOG_FILE)
    ours = owners(log)
    in_main = {po_key(r.get("PO번호", "")) for r in read_csv(data / "출하기록.csv")}
    rows = read_ledger(data)
    before = [replace(r) for r in rows]
    short, no_short = short_name(data, customer, [p.customer for p in pos])
    added, changed, filled, removed, notes, records = [], [], [], [], [], []
    stamp = f"{now:%Y-%m-%d %H:%M:%S}"
    if no_short and done:
        notes.append(f"고객표에 맞는 약칭이 없어 PO누적의 고객 칸에 폴더 이름 '{customer}' 을 적었습니다")

    def record(po_no: str, lines, order: str, what: str) -> None:
        for l in lines:
            records.append({"일시": stamp, "고객": customer, "PO번호": po_no, "줄": l.line, "고객 품목코드": l.part, "공장 품목코드": l.factory,
                            "주문 수량": show(l.ordered), "출하 수량": show(l.shipped), "공장 주문번호": order, "한 일": what, "마지막 출하": l.last_ship})

    done.sort(key=lambda out: (out.date or "9999", out.po_no))
    kept: list[OutPo] = []                             # 넣었거나 이미 있어 그대로 둔 PO(공장코드 파일에는 이것들의 짝만 넣는다)
    for out in done:
        key = po_key(out.po_no)
        have = [i for i, r in enumerate(rows) if po_key(r.po_no) == key]
        fresh = _rows(out, short)
        same_items = {item_code(rows[i].part) for i in have} == {item_code(l.part) for l in out.lines}
        if not have and key in in_main:             # 지금 프로그램이 출하한 PO 인데 PO누적에 줄이 없다: 넣으면 같은 출하를 두 번 센다
            problems.append(Problem(f"PO {out.po_no}", "지금 프로그램(PO 작업실)의 출하기록에 이 PO 의 출하가 있는데 PO누적에는 줄이 없습니다. "
                                    "같은 출하를 두 번 셀 수 있어 넣지 않았습니다. 대표에게 알려 주세요", out.po_no))
            continue
        elif not have:
            rows.extend(fresh)
            added.append(out)
            record(out.po_no, out.lines, out.factory_order, NEW)
        elif key in ours and ours[key] != customer:
            problems.append(Problem(f"PO {out.po_no}", f"같은 PO번호가 다른 고객 폴더({ours[key]})의 PO 로 이미 PO누적에 있습니다. 넣지 않았습니다", out.po_no))
            continue
        elif key in ours and key not in in_main:       # 이 프로그램이 넣었고 지금 프로그램이 아직 출하하지 않은 PO: 새로 읽은 서류대로
            old = {item_code(rows[i].part): rows[i] for i in have}
            for r in fresh:                            # PO번호 표기는 있던 줄의 것을 지킨다(지금 프로그램이 「PO-1001」로 정리한 줄을
                r.po_no = rows[have[0]].po_no          # 「PO 1001」로 되돌리면 그쪽이 그 PO 를 찾지 못한다 — 검토 12-02)
            for r in fresh:                            # 나중에 사람(또는 지금 프로그램)이 채운 칸은 지우지 않는다
                was = old.get(item_code(r.part))
                if was is None:
                    continue                           # 다시 읽어 품목이 달라진 줄
                r.customer, r.tp, r.keyin = was.customer, was.tp, was.keyin
                if was.factory.strip() and not r.factory:
                    r.factory, r.spec = was.factory, was.spec
                elif was.factory.strip() and squash(was.factory) != squash(r.factory):
                    notes.append(f"PO {out.po_no} {r.part}: PO누적에는 {was.factory}, 보관 서류에는 {r.factory} 입니다. 바꾸지 않았습니다")
                    r.factory, r.spec = was.factory, was.spec
                if was.factory_order.strip() and not r.factory_order:
                    r.factory_order = was.factory_order
                elif was.factory_order.strip() and squash(was.factory_order) != squash(r.factory_order):
                    text = f"PO {out.po_no}: PO누적의 공장 PO 번호는 {was.factory_order}, 보관 서류는 {r.factory_order} 입니다. 바꾸지 않았습니다"
                    if text not in notes:
                        notes.append(text)
                    r.factory_order = was.factory_order
            if [vars(rows[i]) for i in have] != [vars(r) for r in fresh]:
                first, gone = have[0], set(have)
                rows[:] = [r for i, r in enumerate(rows) if i not in gone]
                rows[first:first] = fresh
                changed.append(out)
                record(out.po_no, out.lines, out.factory_order, CHANGED)
        elif not same_items or len({item_code(rows[i].part) for i in have}) != len(have):
            problems.append(Problem(f"PO {out.po_no}", f"PO누적에 같은 번호의 PO({rows[have[0]].po_no} · {rows[have[0]].customer})가 있지만 품목이 달라 "
                                    "다른 PO 로 보입니다. 넣지 않았습니다", out.po_no))
            continue
        else:                                          # 다른 길로 이미 있는 PO: 빈 칸만 채운다. 수량 · 상태는 건드리지 않는다
            cells = 0
            for l in out.lines:
                r = next(rows[i] for i in have if item_code(rows[i].part) == item_code(l.part))
                if l.factory and not r.factory.strip():
                    r.factory, r.spec = l.factory, l.spec
                    cells += 1
                elif l.factory and squash(r.factory) != squash(l.factory):
                    notes.append(f"PO {out.po_no} {r.part}: PO누적에는 {r.factory}, 보관 서류에는 {l.factory} 입니다. 바꾸지 않았습니다")
                elif l.factory and l.spec and not r.spec.strip():
                    r.spec = l.spec
                    cells += 1
            if out.factory_order:
                for i in have:
                    if not rows[i].factory_order.strip():
                        rows[i].factory_order = out.factory_order
                        cells += 1
                    elif squash(rows[i].factory_order) != squash(out.factory_order):
                        text = f"PO {out.po_no}: PO누적의 공장 PO 번호는 {rows[i].factory_order}, 보관 서류는 {out.factory_order} 입니다. 바꾸지 않았습니다"
                        if text not in notes:
                            notes.append(text)
            filled.append((out, cells))
            if cells:
                record(out.po_no, out.lines, out.factory_order, FILLED)
        notes.extend(f"PO {out.po_no}: {note}" for note in out.notes)
        kept.append(out)

    # 전에 이 고객에서 넣었는데 이제는 넣을 수 없게 된 PO(확실하지 않게 됐거나 서류에서 사라짐)는 뺀다 — 틀린 줄을 남기지 않는다
    still = {po_key(out.po_no) for out in kept}
    for key, owner in ours.items():
        if owner != customer or key in still or key in in_main:
            continue
        mine_rows = [r for r in rows if po_key(r.po_no) == key]
        if any(r.keyin.strip() for r in mine_rows):    # 지금 프로그램이 정리한 PO(키인 파일이 있다): 빼면 그쪽 결과와 어긋난다
            notes.append(f"PO {mine_rows[0].po_no}: 이제 보관 서류만으로는 확실하지 않거나 서류에서 사라졌지만, PO 작업실에서 정리한 PO 라 "
                         "PO누적에서 빼지 않았습니다. 출하 수량이 맞는지 사람이 한 번 봐 주세요")
            continue
        if mine_rows:
            rows[:] = [r for r in rows if po_key(r.po_no) != key]
            removed.append(mine_rows[0].po_no)
            records.append({"일시": stamp, "고객": customer, "PO번호": mine_rows[0].po_no, "한 일": REMOVED})

    made: list[str] = []
    if [vars(r) for r in rows] != [vars(r) for r in before]:
        path = ledger_path(data)
        path.parent.mkdir(parents=True, exist_ok=True)
        if path.exists():
            backup_copy(path, work / "백업", now)
        else:
            made.append(FILE)
        write_ledger(path, rows)
    if records:
        write_csv(work / LOG_FILE, LOG_COLUMNS, log + records)

    entries = [(l.part, l.factory, l.spec, l.name, f"보관 서류 {customer}/{out.po_no}", f"보관 서류로 맞춤({l.how}) {now:%Y-%m-%d}")
               for out in kept for l in out.lines if l.factory and l.how]
    seen: dict[str, tuple] = {}
    unique = []
    for entry in entries:                              # 한 번에 넣는 것 가운데 같은 품목은 먼저 주문한 것 하나만 표에 넣는다
        first = seen.setdefault(item_code(entry[0]), entry)
        if first is entry:
            unique.append(entry)
        elif squash(first[1]) != squash(entry[1]):
            problems.append(Problem(DIFFERENT, f"{entry[0]}: 표 {first[1]} · 서류 {entry[1]}({entry[4]})"))
    if unique and not (data / CODE_FILE).exists():
        made.append(CODE_FILE)
    items: dict[str, str] = {}                         # 품목코드 → 품목(Item): 이번에 읽은 PO 가운데 「품목-품목코드」로 적힌 것(품목코드 칸 · 품명 칸)
    for entry in entries:
        if item_from(entry[0], entry[3]):
            items.setdefault(item_code(entry[0]), item_from(entry[0], entry[3]))
    report = (add_codes(data / CODE_FILE, unique, now, work / "백업", items) if unique
              else {"added": [], "filled": [], "different": [], "items": []})
    problems.extend(Problem(DIFFERENT, text) for text in report["different"])

    keep = [r for r in read_csv(work / LEFT_FILE) if r.get("고객") != customer]
    write_csv(work / LEFT_FILE, LEFT_COLUMNS, keep + [{"고객": customer, "무엇": p.what, "까닭": p.why, "일시": stamp} for p in problems])
    done_rows = [r for r in read_csv(work / DONE_FILE) if r.get("고객") != customer]
    write_csv(work / DONE_FILE, DONE_COLUMNS, done_rows + [{"고객": customer, "일시": f"{now:%Y-%m-%d %H:%M}", "파일 수": len(listed(data, customer)),
                                                        "읽은 내용": readings_mark(data, customer)}])

    lines = [f"[{customer}] 고객 PO {len(pos)}건 · 공장 출하 {len(shipments)}건 · 고객 CI/DN {len(cidns)}건을 읽었습니다"]
    lines.extend(f"{name} 를 새로 만들었습니다(전에는 없던 파일)" for name in made)
    if added:
        lines.append(f"PO누적: PO {len(added)}건({sum(len(o.lines) for o in added)}줄)을 넣었습니다 — {', '.join(o.po_no for o in added)}")
    if changed:
        lines.append(f"PO누적: PO {len(changed)}건을 새로 읽은 서류대로 고쳤습니다 — {', '.join(o.po_no for o in changed)}")
    if filled:
        lines.append(f"PO누적: PO {len(filled)}건은 이미 PO누적에 있어 빈 칸만 채웠습니다({sum(c for _, c in filled)}칸) — "
                     + ", ".join(o.po_no for o, _ in filled))
    if removed:
        lines.append(f"PO누적: 전에 넣었던 PO {len(removed)}건을 PO누적에서 뺐습니다(이제 서류만으로는 확실하지 않거나 서류에서 사라졌습니다 · "
                     f"빼기 전 파일은 백업에 있습니다) — {', '.join(removed)}")
    if report["added"]:
        lines.append(f"공장코드: {len(report['added'])}개를 넣었습니다 — {', '.join(report['added'])}")
    if report["filled"]:
        lines.append(f"공장코드: 사양 코드 {len(report['filled'])}칸을 채웠습니다 — {', '.join(report['filled'])}")
    if report["items"]:
        lines.append(f"공장코드: Item {len(report['items'])}칸을 채웠습니다 — {', '.join(report['items'])}")
    wrote = {text.rsplit("(", 1)[1].rstrip(")") for text in report["items"]}
    other = sorted({f"{entry[0]}" for entry in entries if item_code(entry[0]) in items} - wrote) if items and (data / CODE_FILE).exists() else []
    if other:       # 표에 이미 다른 품목이 적혀 있으면 바꾸지 않는다. 서류의 것과 다른지는 사람이 본다
        table_items = _table_items(data / CODE_FILE)
        differ = [f"{code}: 표 {table_items[item_code(code)]} · 서류 {items[item_code(code)]}" for code in other
                  if table_items.get(item_code(code)) and squash(table_items[item_code(code)]) != squash(items[item_code(code)])]
        if differ:
            notes.append("공장코드 파일의 Item 이 서류에 적힌 품목과 다릅니다. 바꾸지 않았습니다 — " + ", ".join(differ))
    if not (added or changed or removed or report["added"] or report["filled"] or report["items"] or any(c for _, c in filled)):
        lines.append("새로 넣은 것이 없습니다")
    lines.extend(f"알림: {note}" for note in notes)
    partial = [o for o in added + changed if any(l.shipped > 0 for l in o.lines) and any(l.shipped < l.ordered for l in o.lines)]
    if partial:
        lines.append(f"일부만 선적한 PO {len(partial)}건: {', '.join(o.po_no for o in partial)} — 나머지 공장 서류가 오면 PO 작업실에서 그 PO 의 "
                     "PDF 를 PO입력 폴더에 넣고 「PO 정리해 줘」를 한 다음 「공장 CI 왔어」를 하세요. 이미 나간 수량은 PO 작업실이 이어서 셉니다"
                     "(PO 작업실이 2026-12-02 이후 판이어야 합니다)")
    differ = [p for p in problems if p.what == DIFFERENT]
    problems = [p for p in problems if p.what != DIFFERENT]
    if differ:
        lines.append(f"표와 다름 {len(differ)}건(같은 고객 품목인데 공장코드가 공장코드 파일과 다릅니다. 공장코드 파일은 그대로 두었고, "
                     "PO누적의 그 PO 줄에는 서류의 코드를 적었습니다):")
        lines.extend(f"  {p.why}" for p in differ)
    if problems:
        lines.append(f"못 넣은 것 {len(problems)}건:")
        lines.extend(f"  {p.what} — {p.why}" for p in problems)
        if any(p.what.startswith("파일") for p in problems):
            lines.append("  ※ 읽지 못한 파일이 출하 서류라면, 이 고객의 PO 가운데 출하 수량이 실제보다 적게 적힌 것이 있을 수 있습니다. "
                         "그 파일이 무엇인지 사람이 한 번 봐 주세요")
    return lines


def partial_lines(data: Path) -> list[str]:
    """이 프로그램이 넣은 PO 가운데 일부만 선적한 것."""
    ours = owners(read_csv(work_dir(data) / LOG_FILE))
    by_po: dict[str, list[Row]] = {}
    for r in read_ledger(data):
        if po_key(r.po_no) in ours:
            by_po.setdefault(r.po_no, []).append(r)
    lines = []
    for po_no, rows in by_po.items():
        if any(r.shipped > 0 for r in rows) and any(r.left > 0 for r in rows):
            lines.append(f"PO {po_no} ({rows[0].customer})")
            lines.extend(f"  {r.part} 주문 {show(r.ordered)} · 출하 {show(r.shipped)} · 남은 {show(r.left)}" for r in rows)
    return lines or ["일부만 선적한 PO 가 없습니다"]
