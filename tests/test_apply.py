"""조사 → 읽기 → 맞추기 → 두 파일에 넣기를 가짜(ACME) 폴더로 끝까지."""
import csv
import json
from datetime import date
from decimal import Decimal

import openpyxl
import pytest

from archive.codes import CODE_COLUMNS, CODE_FILE, load_codes
from archive.ledger import COLUMNS, DONE, OPEN, ledger_path, read_ledger
from archive.store import fingerprint, read_path, work_dir
from tests.helpers import NOW, cidn_doc, code, complete_order, factory_doc, po_doc, put, run

D = Decimal


@pytest.fixture
def box(tmp_path):
    root, data = tmp_path / "보관", tmp_path / "PO작업실"
    root.mkdir()
    data.mkdir()
    return root, data


def table(data):
    ws = openpyxl.load_workbook(data / CODE_FILE).worksheets[0]
    head = [c.value for c in ws[1]]
    return [dict(zip(head, [c.value for c in r])) for r in ws.iter_rows(min_row=2) if r[1].value]


def rows_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def test_scan_lists_customers_and_changes_nothing(box):
    root, data = box
    complete_order(root, data)
    (root / "ACME" / "~$temp.xlsx").write_bytes(b"x")
    (root / "BETA").mkdir()
    out = run(data, "scan", str(root))
    assert "고객 폴더 2개" in out and "ACME: 파일 4개" in out and "BETA: 파일 0개" in out
    assert not (data / CODE_FILE).exists() and not ledger_path(data).exists()
    listed = rows_csv(work_dir(data) / "목록.csv")
    assert len(listed) == 4 and {r["고객"] for r in listed} == {"ACME"} and all(len(r["지문"]) == 16 for r in listed)
    assert (work_dir(data) / "읽음").is_dir()                                # 읽은 내용 파일을 쓸 폴더는 조사 때 만들어 둔다


def test_next_tells_what_to_read_and_where_to_write(box):
    root, data = box
    put(root, data, "ACME/PO-1001/PO.pdf")                      # 아직 읽지 않은 파일
    put(root, data, "ACME/PO-1001/ci.pdf", [factory_doc()])     # 읽은 파일
    run(data, "scan", str(root))
    todo = json.loads(run(data, "next").split("\n읽을 파일")[0])
    assert [t["파일"] for t in todo] == ["ACME/PO-1001/PO.pdf"]
    assert todo[0]["읽을파일"].endswith("PO.pdf") and todo[0]["쓸파일"] == str(read_path(data, todo[0]["지문"]))
    assert "읽을 파일 1개" in run(data, "next") and "ACME" in run(data, "status")
    assert "아직 넣지 않음" in run(data, "status")


def test_complete_order_fills_both_files(box):
    root, data = box
    complete_order(root, data)
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert "PO누적: PO 1건(2줄)을 넣었습니다" in out and "공장코드: 2개를 넣었습니다" in out, out
    assert "PO누적.xlsx 를 새로 만들었습니다" in out and "공장코드.xlsx 를 새로 만들었습니다" in out
    assert "넣음 2026-11-29 10:00" in run(data, "status")
    assert "모두 넣었습니다" in run(data, "next")
    rows = read_ledger(data)
    assert [(r.po_no, r.customer, r.po_date, r.line, r.part, r.factory, r.spec, r.ordered, r.shipped, r.left, r.factory_order, r.last_ship, r.status)
            for r in rows] == [
        ("PO-1001", "ACME", date(2026, 3, 1), 1, "0120A001", "ACMEA-00000001", "ACMEA/X/1", D(10), D(10), D(0), "140000000001", "2026-03-20", DONE),
        ("PO-1001", "ACME", date(2026, 3, 1), 2, "0120A002", "ACMEB-00000002", "", D(4), D(4), D(0), "140000000001", "2026-03-20", DONE)]
    assert all(r.tp == "" and r.keyin == "" for r in rows)
    got = table(data)
    assert [(r["Item Code"], r["Factory Code"], r["Spec Code"], r["품명"], r["출처"], r["넣은 날"]) for r in got] == [
        ("0120A001", "ACMEA-00000001", "ACMEA/X/1", "Coolant unit", "보관 서류 ACME/PO-1001", "2026-11-29"),
        ("0120A002", "ACMEB-00000002", None, "Manifold", "보관 서류 ACME/PO-1001", "2026-11-29")]
    assert all(r["확인"].startswith("보관 서류로 맞춤(수량)") and "확인 필요" not in r["확인"] for r in got)
    ws = openpyxl.load_workbook(ledger_path(data))["PO누적"]
    assert [c.value for c in ws[1]] == COLUMNS and ws.cell(2, 5).number_format == "@" and ws.cell(2, 12).number_format == "@"
    assert [c.value for c in openpyxl.load_workbook(data / CODE_FILE).worksheets[0][1]] == CODE_COLUMNS


def test_factory_price_and_amounts_are_nowhere_in_the_results(box):
    root, data = box
    complete_order(root, data)
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert "7.100" not in out and "9,700" not in out
    for path in list(data.rglob("*.csv")) + [data / CODE_FILE, ledger_path(data)]:
        if path.suffix == ".csv":
            text = path.read_text(encoding="utf-8-sig")
        else:
            text = " ".join(str(c.value) for ws in openpyxl.load_workbook(path).worksheets for r in ws.iter_rows() for c in r)
        assert "7.100" not in text and "7100" not in text and "9,700" not in text and "9700" not in text, path.name


def test_po_alone_goes_in_as_an_open_order(box):
    root, data = box
    put(root, data, "ACME/PO-2002.pdf", [po_doc("PO-2002")])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    assert [(r.shipped, r.left, r.status, r.factory, r.factory_order) for r in read_ledger(data)] == [
        (D(0), D(10), OPEN, "", ""), (D(0), D(4), OPEN, "", "")]
    assert not (data / CODE_FILE).exists()


def test_running_again_adds_nothing_twice_and_picks_up_new_documents(box):
    root, data = box
    put(root, data, "ACME/PO-1001/PO.pdf", [po_doc()])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    run(data, "apply", "ACME")
    assert len(read_ledger(data)) == 2
    put(root, data, "ACME/PO-1001/ci.pdf", [factory_doc("공장CI")])              # 나중에 읽은 공장 서류
    put(root, data, "ACME/PO-1001/cidn.pdf", [cidn_doc()])
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    rows = read_ledger(data)
    assert len(rows) == 2 and [(r.shipped, r.factory, r.status) for r in rows] == [(D(10), "ACMEA-00000001", DONE), (D(4), "ACMEB-00000002", DONE)], out
    run(data, "apply", "ACME")
    assert len(read_ledger(data)) == 2 and len(table(data)) == 2
    assert list((work_dir(data) / "백업").glob("PO누적_*.xlsx"))


def test_po_already_in_the_ledger_from_the_main_program_only_gets_blank_cells(box):
    from archive.ledger import Row, write_ledger
    root, data = box
    old = [Row("PO-1001", "ACME-OLD", date(2026, 3, 1), 1, "0120A001", "", "", D(10), D(3), D(7), "Q-1", "", "키인_PO-1001.xlsx", "2026-03-09", OPEN),
           Row("PO-1001", "ACME-OLD", date(2026, 3, 1), 2, "0120A002", "ACMEKEEP-00000009", "", D(4), D(0), D(4), "", "", "키인_PO-1001.xlsx", "", OPEN)]
    ledger_path(data).parent.mkdir(parents=True)
    write_ledger(ledger_path(data), old)
    complete_order(root, data)
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    rows = read_ledger(data)
    assert [(r.customer, r.factory, r.shipped, r.left, r.tp, r.keyin, r.factory_order) for r in rows] == [
        ("ACME-OLD", "ACMEA-00000001", D(3), D(7), "Q-1", "키인_PO-1001.xlsx", "140000000001"),      # 빈 칸만 채움. 수량은 그대로
        ("ACME-OLD", "ACMEKEEP-00000009", D(0), D(4), "", "키인_PO-1001.xlsx", "140000000001")]     # 있는 값은 바꾸지 않음
    assert "이미 PO누적에 있어 빈 칸만 채웠습니다" in out and "ACMEKEEP-00000009" in out


def test_code_already_in_the_table_is_not_overwritten_and_the_ledger_gets_the_real_one(box):
    from archive.codes import add_codes
    root, data = box
    add_codes(data / CODE_FILE, [("0120A001", "ACMEOLD-00000007", "", "", "시험", "시험")], NOW, work_dir(data) / "백업")
    complete_order(root, data)
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert load_codes(data / CODE_FILE)["0120a001"][1] == "ACMEOLD-00000007"
    assert read_ledger(data)[0].factory == "ACMEA-00000001"
    assert "표와 다름 1건" in out and "ACMEOLD-00000007" in out and "못 넣은 것" not in out      # 넣은 것이다(못 넣은 것이 아님)
    assert "PO누적의 그 PO 줄에는 서류의 코드를 적었습니다" in out
    assert "표와 다름 1건" in run(data, "left") and "못 넣은 것 0건" in run(data, "left")
    left = rows_csv(work_dir(data) / "못넣음.csv")
    assert any(r["무엇"] == "표와 다름" and "0120A001" in r["까닭"] for r in left)


def test_unclear_things_are_listed_with_reasons_and_left_out(box):
    root, data = box
    put(root, data, "ACME/a/PO.pdf", [po_doc("PO-1")])
    put(root, data, "ACME/b/PO.pdf", [po_doc("PO-2", day="2026-03-02")])
    put(root, data, "ACME/b/ci.pdf", [factory_doc("공장CI")])                    # 고객 CI 가 없어 어느 PO 인지 모른다
    put(root, data, "ACME/c/scan.pdf", [], state="읽지 못함", why="스캔이 흐려 수량을 읽을 수 없음")
    put(root, data, "ACME/c/PL.pdf", [], state="해당 없음")
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert read_ledger(data) == [] and "못 넣은 것 4건" in out, out
    assert "읽지 못한 파일이 출하 서류라면" in out
    left = rows_csv(work_dir(data) / "못넣음.csv")
    assert {r["고객"] for r in left} == {"ACME"} and any("스캔이 흐려" in r["까닭"] for r in left)
    assert "PO-1" in run(data, "left") and "해당 없음" not in run(data, "left")


def test_ci_and_dn_that_disagree_stop_that_shipment(box):
    root, data = box
    put(root, data, "ACME/PO.pdf", [po_doc()])
    put(root, data, "ACME/ci.pdf", [factory_doc("공장CI")])
    put(root, data, "ACME/dn.pdf", [factory_doc("공장DN", items=(("ACMEA-00000001", "", "9", ""), ("ACMEB-00000002", "", "4", "")))])
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert "CI 와 DN 의 수량이 다릅니다" in out
    assert read_ledger(data) == []                 # 그 출하가 이 PO 의 것일 수 있어 출하 수량을 모른다 — PO 도 넣지 않는다
    put(root, data, "ACME/cidn.pdf", [cidn_doc()])                          # 고객 CI 가 있으면 수량은 그것으로 센다
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert [(r.shipped, r.factory) for r in read_ledger(data)] == [(D(10), ""), (D(4), "")], out


def test_unread_files_stop_the_customer_until_they_are_read(box):
    root, data = box
    complete_order(root, data)
    put(root, data, "ACME/PO-1001/extra.pdf")
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert "아직 읽지 않은 파일이 1개" in out and not ledger_path(data).exists()


def test_check_catches_a_badly_written_reading(box):
    root, data = box
    path = put(root, data, "ACME/PO.pdf", [dict(po_doc(), 발주일="3 March 2026")])
    bad = put(root, data, "ACME/ci.pdf", [factory_doc(items=(("ACMEA-00000001", "", "1,5,0", ""),))])
    run(data, "scan", str(root))
    out = run(data, "check", str(read_path(data, fingerprint(path))), str(read_path(data, fingerprint(bad))))
    assert "발주일" in out and "YYYY-MM-DD" in out and "1,5,0" in out and "고쳐야 할 파일 2개" in out
    assert code(data, "check", str(read_path(data, fingerprint(path)))) == 1 and code(data, "status") == 0
    assert "고쳐야" in run(data, "apply", "ACME") and not ledger_path(data).exists()


def test_partially_shipped_pos_are_listed(box):
    root, data = box
    put(root, data, "ACME/PO.pdf", [po_doc()])
    put(root, data, "ACME/ci.pdf", [factory_doc("공장CI", items=(("ACMEA-00000001", "", "6", ""),))])
    put(root, data, "ACME/cidn.pdf", [cidn_doc(items=(("0120A001", "6"),))])
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert "일부만 선적한 PO 1건" in out
    assert "PO-1001" in run(data, "partial") and "0120A001 주문 10 · 출하 6 · 남은 4" in run(data, "partial")


def test_customer_name_uses_the_short_name_from_the_customer_table(box):
    root, data = box
    wb = openpyxl.Workbook()
    wb.active.append(["약칭", "고객명에 들어가는 글자"])
    wb.active.append(["ACMECOOL", "ACME Cooling"])
    wb.save(data / "고객표.xlsx")
    put(root, data, "에이씨엠이/PO.pdf", [po_doc()])
    run(data, "scan", str(root))
    run(data, "apply", "에이씨엠이")
    assert read_ledger(data)[0].customer == "ACMECOOL"


def test_all_goes_through_every_customer_that_is_ready(box):
    root, data = box
    complete_order(root, data, "ACME", "PO-1001")
    put(root, data, "BETA/PO.pdf", [po_doc("PO-9", customer="Beta")])
    put(root, data, "GAMMA/PO.pdf")                                              # 아직 읽지 않음
    run(data, "scan", str(root))
    out = run(data, "apply", "--all")
    assert "ACME" in out and "BETA" in out and "GAMMA: 아직 읽지 않은 파일이 1개" in out
    assert "아직 넣지 않은 고객" not in run(data, "next")                         # 읽을 것이 남았으면 읽을 파일부터 알려 준다
    assert {r.po_no for r in read_ledger(data)} == {"PO-1001", "PO-9"}
