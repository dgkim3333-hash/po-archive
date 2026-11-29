"""한 고객의 읽은 내용을 맞춰 두 파일(PO누적 · 공장코드)에 넣는다. 확실한 것만 넣고, 못 넣은 것은 까닭과 함께 남긴다."""
import io
from dataclasses import replace
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import openpyxl

from archive import docs
from archive.codes import CODE_FILE, add_codes, load_codes
from archive.keys import exact, item_code, po_key, show, squash
from archive.ledger import DONE, FILE, OPEN, Row, ledger_path, read_ledger, write_ledger
from archive.matching import OutPo, Problem, match
from archive.store import (StoreError, backup_copy, is_locked, listed, read_csv, read_path, work_dir, write_csv)

LOG_FILE, LOG_COLUMNS = "기록.csv", ["일시", "고객", "PO번호", "줄", "고객 품목코드", "공장 품목코드", "주문 수량", "출하 수량", "공장 주문번호", "한 일"]
LEFT_FILE, LEFT_COLUMNS = "못넣음.csv", ["고객", "무엇", "까닭", "일시"]
DONE_FILE, DONE_COLUMNS = "넣음.csv", ["고객", "일시", "파일 수"]
NEW, CHANGED, FILLED = "새 줄", "새 서류대로 고침", "빈 칸 채움"
DIFFERENT = "표와 다름"


def customer_files(data: Path, customer: str):
    """그 고객의 파일들을 (읽음 · 아직 · 고쳐야 함 · 읽지 못함)으로 나눈다."""
    ready, unread, bad, unreadable = [], [], [], []
    for row in listed(data, customer):
        path = read_path(data, row["지문"])
        if not path.exists():
            unread.append(row)
            continue
        body, errors = docs.load(path)
        if errors:
            bad.append((row["경로"], errors))
        elif body["읽기상태"] == docs.UNREAD:
            unreadable.append((row["경로"], str(body.get("읽지못한이유", ""))))
        elif body["읽기상태"] == docs.READ:
            ready.append((row["경로"], body))
    return ready, unread, bad, unreadable


def short_name(data: Path, customer: str, names: list[str]) -> str:
    """PO누적의 고객 칸: 고객표에 맞는 약칭이 있으면 약칭, 없으면 고객 폴더 이름."""
    path = Path(data) / "고객표.xlsx"
    if not path.exists():
        return customer
    try:
        wb = openpyxl.load_workbook(io.BytesIO(path.read_bytes()), data_only=True)
        rows = list(wb.worksheets[0].iter_rows(values_only=True))
        wb.close()
    except Exception:
        return customer
    header = [str(v).strip() if v is not None else "" for v in (rows[0] if rows else [])]
    if "약칭" not in header or "고객명에 들어가는 글자" not in header:
        return customer
    short_at, key_at = header.index("약칭"), header.index("고객명에 들어가는 글자")
    best = ("", "")
    for row in rows[1:]:
        short = str(row[short_at] or "").strip() if short_at < len(row) else ""
        word = str(row[key_at] or "").strip() if key_at < len(row) else ""
        if short and word and any(squash(word) in squash(name) for name in [customer, *names] if name) and len(word) > len(best[0]):
            best = (word, short)
    return best[1] or customer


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


def apply_customer(data: Path, customer: str, now: datetime) -> list[str]:
    """그 고객의 읽은 내용을 두 파일에 넣고, 화면에 보일 줄들을 돌려준다."""
    data = Path(data)
    ready, unread, bad, unreadable = customer_files(data, customer)
    if unread:
        return [f"{customer}: 아직 읽지 않은 파일이 {len(unread)}개 있습니다. 먼저 읽으세요(next \"{customer}\"). 아무것도 넣지 않았습니다"]
    if bad:
        lines = [f"{customer}: 고쳐야 할 읽은 내용 파일이 {len(bad)}개 있습니다. 아무것도 넣지 않았습니다"]
        return lines + [f"  {rel}: {'; '.join(errors[:3])}" for rel, errors in bad]
    pos, shipments, cidns, problems = docs.build(ready)
    done, more = match(pos, shipments, cidns)
    problems = problems + more + [Problem(f"파일 {rel}", f"읽지 못함: {why}") for rel, why in unreadable]
    for path in (ledger_path(data), data / CODE_FILE):
        if is_locked(path):
            raise StoreError(f"{path.name} 가 엑셀에 열려 있습니다. 닫고 다시 하세요(아무것도 넣지 않았습니다)")
    table_before = load_codes(data / CODE_FILE)        # 표를 읽을 수 없으면 PO누적도 쓰기 전에 멈춘다

    log = read_csv(work_dir(data) / LOG_FILE)
    ours = {po_key(r["PO번호"]) for r in log if r.get("한 일") == NEW}
    in_main = {po_key(r.get("PO번호", "")) for r in read_csv(data / "출하기록.csv")}
    rows = read_ledger(data)
    before = [replace(r) for r in rows]
    short = short_name(data, customer, [p.customer for p in pos])
    added, changed, filled, notes, records = [], [], [], [], []
    stamp = f"{now:%Y-%m-%d %H:%M:%S}"

    def record(out: OutPo, what: str) -> None:
        for l in out.lines:
            records.append({"일시": stamp, "고객": customer, "PO번호": out.po_no, "줄": l.line, "고객 품목코드": l.part, "공장 품목코드": l.factory,
                            "주문 수량": show(l.ordered), "출하 수량": show(l.shipped), "공장 주문번호": out.factory_order, "한 일": what})

    done.sort(key=lambda out: (out.date or "9999", out.po_no))
    for out in done:
        key = po_key(out.po_no)
        notes.extend(f"PO {out.po_no}: {note}" for note in out.notes)
        have = [i for i, r in enumerate(rows) if po_key(r.po_no) == key]
        fresh = _rows(out, short)
        if not have:
            rows.extend(fresh)
            added.append(out)
            record(out, NEW)
        elif key in ours and key not in in_main:       # 이 프로그램이 넣었고 지금 프로그램이 아직 출하하지 않은 PO: 새로 읽은 서류대로
            old = {rows[i].line: rows[i] for i in have}
            for r in fresh:
                if r.line in old:
                    r.customer, r.tp, r.keyin = old[r.line].customer, old[r.line].tp, old[r.line].keyin
            if [vars(rows[i]) for i in have] != [vars(r) for r in fresh]:
                first = have[0]
                rows[:] = [r for i, r in enumerate(rows) if i not in set(have)]
                rows[first:first] = fresh
                changed.append(out)
                record(out, CHANGED)
        else:                                          # 다른 길로 이미 있는 PO: 빈 칸만 채운다. 수량 · 상태는 건드리지 않는다
            cells = 0
            for l in out.lines:
                mine = [rows[i] for i in have if item_code(rows[i].part) == item_code(l.part)]
                if len(mine) != 1:
                    continue
                r = mine[0]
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
                        text = f"PO {out.po_no}: PO누적의 공장 주문번호는 {rows[i].factory_order}, 보관 서류는 {out.factory_order} 입니다. 바꾸지 않았습니다"
                        if text not in notes:
                            notes.append(text)
            filled.append((out, cells))
            if cells:
                record(out, FILLED)
    made: list[str] = []
    if [vars(r) for r in rows] != [vars(r) for r in before]:
        path = ledger_path(data)
        path.parent.mkdir(parents=True, exist_ok=True)
        if not path.exists():
            made.append(FILE)
        if path.exists():
            backup_copy(path, work_dir(data) / "백업", now)
        write_ledger(path, rows)

    entries = [(l.part, l.factory, l.spec, l.name, f"보관 서류 {customer}/{out.po_no}", f"보관 서류로 맞춤({l.how}) {now:%Y-%m-%d}")
               for out in done for l in out.lines if l.factory and l.how]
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
    report = add_codes(data / CODE_FILE, unique, now, work_dir(data) / "백업") if unique else {"added": [], "filled": [], "different": []}
    problems.extend(Problem(DIFFERENT, text) for text in report["different"])
    del table_before
    done_rows = [r for r in read_csv(work_dir(data) / DONE_FILE) if r.get("고객") != customer]
    write_csv(work_dir(data) / DONE_FILE, DONE_COLUMNS,
              done_rows + [{"고객": customer, "일시": f"{now:%Y-%m-%d %H:%M}", "파일 수": len(listed(data, customer))}])

    if records:
        write_csv(work_dir(data) / LOG_FILE, LOG_COLUMNS, log + records)
    keep = [r for r in read_csv(work_dir(data) / LEFT_FILE) if r.get("고객") != customer]
    write_csv(work_dir(data) / LEFT_FILE, LEFT_COLUMNS,
              keep + [{"고객": customer, "무엇": p.what, "까닭": p.why, "일시": stamp} for p in problems])

    lines = [f"[{customer}] 고객 PO {len(pos)}건 · 공장 출하 {len(shipments)}건 · 고객 CI/DN {len(cidns)}건을 읽었습니다"]
    lines.extend(f"{name} 를 새로 만들었습니다(전에는 없던 파일)" for name in made)
    if added:
        lines.append(f"PO누적: PO {len(added)}건({sum(len(o.lines) for o in added)}줄)을 넣었습니다 — {', '.join(o.po_no for o in added)}")
    if changed:
        lines.append(f"PO누적: PO {len(changed)}건을 새로 읽은 서류대로 고쳤습니다 — {', '.join(o.po_no for o in changed)}")
    if filled:
        lines.append(f"PO누적: PO {len(filled)}건은 이미 PO누적에 있어 빈 칸만 채웠습니다({sum(c for _, c in filled)}칸) — "
                     + ", ".join(o.po_no for o, _ in filled))
    if report["added"]:
        lines.append(f"공장코드: {len(report['added'])}개를 넣었습니다 — {', '.join(report['added'])}")
    if report["filled"]:
        lines.append(f"공장코드: 사양 코드 {len(report['filled'])}칸을 채웠습니다 — {', '.join(report['filled'])}")
    if not (added or changed or report["added"] or report["filled"] or any(c for _, c in filled)):
        lines.append("새로 넣은 것이 없습니다")
    lines.extend(f"알림: {note}" for note in notes)
    partial = [o for o in added + changed if any(l.shipped > 0 for l in o.lines) and any(l.shipped < l.ordered for l in o.lines)]
    if partial:
        lines.append(f"일부만 선적한 PO {len(partial)}건: {', '.join(o.po_no for o in partial)} — 나머지 공장 서류가 오면 「공장 CI 왔어」를 하기 "
                     "전에 대표에게 알려 주세요(지금 프로그램은 예전 출하분을 모릅니다)")
    differ = [p for p in problems if p.what == DIFFERENT]
    problems = [p for p in problems if p.what != DIFFERENT]
    if differ:
        lines.append(f"표와 다름 {len(differ)}건(같은 고객 품목인데 공장 품목코드가 공장코드 파일과 다릅니다. 공장코드 파일은 그대로 두었고, "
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
    ours = {po_key(r["PO번호"]) for r in read_csv(work_dir(data) / LOG_FILE) if r.get("한 일") == NEW}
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


__all__ = ["apply_customer", "customer_files", "partial_lines", "FILE", "Decimal"]
