"""일부만 선적한 PO 의 예전 출하분을 지금 프로그램(PO 작업실)이 이어서 세게 한다(설계 9절).

이 프로그램은 넣은 PO 의 출하 수량 · 마지막 출하 날짜를 `기록.csv` 에 남기고, 지금 프로그램이 그것을 읽는다.
"""
import csv
import sys
from datetime import datetime
from decimal import Decimal as D
from pathlib import Path

import pytest

from archive.ledger import ledger_path, read_ledger
from archive.store import read_csv, work_dir
from archive.work import LOG_FILE
from tests.helpers import cidn_doc, factory_doc, po_doc, put, run

MAIN = Path(__file__).resolve().parents[2] / "po-workroom"
LATER = datetime(2026, 11, 30, 9, 0, 0)


@pytest.fixture
def box(tmp_path):
    root, data = tmp_path / "보관", tmp_path / "PO작업실"
    root.mkdir()
    data.mkdir()
    return root, data


def partial(root, data):
    """10개 가운데 6개만 나간 PO."""
    put(root, data, "ACME/PO.pdf", [po_doc()])
    put(root, data, "ACME/ci.pdf", [factory_doc("공장CI", items=(("ACMEA-00000001", "", "6", ""),))])
    put(root, data, "ACME/cidn.pdf", [cidn_doc(items=(("0120A001", "6"),))])
    run(data, "scan", str(root))
    return run(data, "apply", "ACME")


def ship_record(data, po="PO-1001", part="0120A001", qty="3"):
    with open(data / "출하기록.csv", "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows([["일시", "PO번호", "회차", "파트넘버", "수량", "파일", "공장서류"], ["2026-11-30 09:00:00", po, "1", part, qty, "x", ""]])


def test_the_log_keeps_the_last_shipment_date(box):
    root, data = box
    partial(root, data)
    rows = {r["고객 품목코드"]: r for r in read_csv(work_dir(data) / LOG_FILE)}
    assert (rows["0120A001"]["출하 수량"], rows["0120A001"]["마지막 출하"]) == ("6", "2026-03-20")
    assert (rows["0120A002"]["출하 수량"], rows["0120A002"]["마지막 출하"]) == ("0", "")


def test_a_log_written_before_the_date_column_is_kept_and_extended(box):
    root, data = box
    partial(root, data)
    path = work_dir(data) / LOG_FILE
    old = [{k: v for k, v in r.items() if k != "마지막 출하"} for r in read_csv(path)]
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=list(old[0]))
        writer.writeheader()
        writer.writerows(old)
    put(root, data, "ACME/ci2.pdf", [factory_doc("공장CI", "DN-0002", day="2026-04-10", items=(("ACMEA-00000001", "", "2", ""),))])
    put(root, data, "ACME/cidn2.pdf", [cidn_doc(day="2026-04-11", items=(("0120A001", "2"),))])
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME", now=LATER)
    rows = read_csv(path)
    assert "새로 읽은 서류대로 고쳤습니다" in out and len(rows) == 4
    assert [r.get("마지막 출하") for r in rows[:2]] == ["", ""]                    # 옛 줄은 그대로(빈 칸)
    assert (rows[2]["한 일"], rows[2]["출하 수량"], rows[2]["마지막 출하"]) == ("새 서류대로 고침", "8", "2026-04-10")


def test_the_message_says_what_to_do_when_the_rest_arrives(box):
    root, data = box
    out = partial(root, data)
    line = next(text for text in out.splitlines() if text.startswith("일부만 선적한 PO 1건"))
    assert "PO입력" in line and "PO 정리해 줘" in line and "공장 CI 왔어" in line
    assert "대표에게 알려" not in line and "예전 출하분을 모릅니다" not in line


def test_po_the_main_program_has_already_shipped_is_not_added_as_new(box):
    """PO누적에는 없는데 출하기록에는 있는 PO: 넣으면 같은 출하를 두 번 세게 된다. 넣지 않는다."""
    root, data = box
    ship_record(data)
    out = partial(root, data)
    assert not ledger_path(data).exists() or read_ledger(data) == []
    assert "못 넣은 것 1건" in out and "출하기록" in out and "PO-1001" in out
    assert read_csv(work_dir(data) / LOG_FILE) == []
    (data / "출하기록.csv").unlink()
    out = run(data, "apply", "ACME", now=LATER)                                 # 출하기록에서 빠지면(취소) 넣는다
    assert "PO 1건(2줄)을 넣었습니다" in out and read_ledger(data)[0].shipped == D(6)


@pytest.mark.skipif(not (MAIN / "workroom" / "earlier.py").exists(), reason="옆 폴더에 po-workroom(예전 출하분을 읽는 판)이 없음")
def test_main_program_reads_the_earlier_shipment_from_our_log(box):
    root, data = box
    partial(root, data)
    sys.path.insert(0, str(MAIN))
    try:
        from workroom import earlier, po_ledger
        found = earlier.earlier(data, "PO-1001")
        assert earlier.earlier_path(data) == work_dir(data) / LOG_FILE
        assert found.known and found.qty("0120A001") == D(6) and found.qty("0120A002") == 0
        assert found.last_of("0120A001") == "2026-03-20" and found.order == "140000000001"
        assert found.factory_of("0120A001") == "ACMEA-00000001"
        po_ledger.resync_po(data, LATER, "PO-1001")                             # 지금 프로그램이 다시 맞춰도 0 으로 돌아가지 않는다
        ship_record(data)                                                       # 지금 프로그램이 3개를 더 내보냄
        po_ledger.resync_po(data, LATER, "PO-1001", refresh={"0120a001"})
    finally:
        sys.path.remove(str(MAIN))
    row = read_ledger(data)[0]
    assert (row.shipped, row.left, row.status, row.last_ship) == (D(9), D(1), "진행 중", "2026-11-30")
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME", now=LATER)                                 # 그 뒤 다시 넣어도 수량 · 기록을 건드리지 않는다
    assert read_ledger(data)[0].shipped == D(9) and "새로 넣은 것이 없습니다" in out
    assert len(read_csv(work_dir(data) / LOG_FILE)) == 2


def test_po_the_main_program_has_processed_is_not_removed(box):
    """지금 프로그램이 정리한 PO(키인 파일이 적힘)는, 서류가 사라져 이제 넣을 수 없게 돼도 PO누적에서 빼지 않는다."""
    from archive.ledger import write_ledger
    root, data = box
    partial(root, data)
    rows = read_ledger(data)
    for row in rows:
        row.keyin = "키인_PO-1001.xlsx"
    write_ledger(ledger_path(data), rows)
    (root / "ACME" / "PO.pdf").unlink()                                         # 고객 PO 가 보관 폴더에서 사라짐
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME", now=LATER)
    after = read_ledger(data)
    assert [(r.po_no, r.shipped, r.keyin) for r in after] == [("PO-1001", D(6), "키인_PO-1001.xlsx"), ("PO-1001", D(0), "키인_PO-1001.xlsx")], out
    assert "뺐습니다" not in out and "PO 작업실에서 정리한 PO" in out
    assert [r["한 일"] for r in read_csv(work_dir(data) / LOG_FILE)] == ["새 줄", "새 줄"]


def test_rows_the_main_program_rewrote_are_left_as_they_are(box):
    """지금 프로그램이 정리해 줄을 바꾼 PO(PO번호 표기 · 키인 · 날짜 모양이 달라짐): 다시 넣어도 그 표기를 지키고, 달라진 것이 없으면 고치지 않는다."""
    from datetime import date
    from archive.ledger import write_ledger
    root, data = box
    partial(root, data)
    for spelling in ("PO-1001", "PO 1001"):
        rows = read_ledger(data)
        for row in rows:
            row.po_no, row.keyin, row.po_date = spelling, "키인_PO-1001.xlsx", date(2026, 3, 1)
        write_ledger(ledger_path(data), rows)
        before = ledger_path(data).read_bytes()
        log = len(read_csv(work_dir(data) / LOG_FILE))
        out = run(data, "apply", "ACME", now=LATER)
        assert "고쳤습니다" not in out and "새로 넣은 것이 없습니다" in out, out
        assert ledger_path(data).read_bytes() == before and len(read_csv(work_dir(data) / LOG_FILE)) == log
        assert {r.po_no for r in read_ledger(data)} == {spelling}
    put(root, data, "ACME/ci2.pdf", [factory_doc("공장CI", "DN-0002", day="2026-04-10", items=(("ACMEA-00000001", "", "2", ""),))])
    put(root, data, "ACME/cidn2.pdf", [cidn_doc(day="2026-04-11", items=(("0120A001", "2"),))])
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME", now=LATER)                                 # 정말 달라졌을 때는 고치되 표기는 지킨다
    rows = read_ledger(data)
    assert "고쳤습니다" in out and {r.po_no for r in rows} == {"PO 1001"} and rows[0].shipped == D(8) and rows[0].keyin == "키인_PO-1001.xlsx"
