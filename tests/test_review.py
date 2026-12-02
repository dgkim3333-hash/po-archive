"""다른 눈의 검토(2026-11-29)에서 나온 것. 가짜(ACME) 자료."""
import csv
import json
from datetime import date
from decimal import Decimal

import openpyxl
import pytest

from archive.codes import CODE_COLUMNS, CODE_FILE, load_codes
from archive.ledger import OPEN, Row, ledger_path, read_ledger, write_ledger
from archive.matching import Cidn, match
from archive.store import fingerprint, read_path, work_dir
from tests.helpers import cidn_doc, code, complete_order, factory_doc, po_doc, put, run
from tests.test_matching import cidn, one, po, ship

D = Decimal
ONE = (("0120A001", "Coolant unit", "20", "900.00"),)


@pytest.fixture
def box(tmp_path):
    root, data = tmp_path / "보관", tmp_path / "PO작업실"
    root.mkdir()
    data.mkdir()
    return root, data


def shipped(data):
    return [(r.po_no, r.part, r.shipped) for r in read_ledger(data)]


# ---- 틀린 값이 들어가던 길 ----
def test_factory_document_kept_twice_is_counted_once(box):
    """같은 공장 CI 가 두 폴더에 한 장씩(사본) 있다. 두 번 더하면 출하가 두 배가 된다."""
    root, data = box
    ten = (("ACMEA-00000001", "", "10", ""),)
    put(root, data, "ACME/PO.pdf", [po_doc(items=ONE)])
    put(root, data, "ACME/a/ci.pdf", [factory_doc("공장CI", items=ten)])
    put(root, data, "ACME/b/ci copy.pdf", [factory_doc("공장CI", items=ten)])
    same = put(root, data, "ACME/c/ci.pdf", [factory_doc("공장CI", items=ten)])
    (root / "ACME/d").mkdir()
    (root / "ACME/d/same bytes.pdf").write_bytes(same.read_bytes())               # 바이트까지 같은 사본
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    assert shipped(data) == [("PO-1001", "0120A001", D(10))]


def test_factory_documents_with_one_number_and_different_contents_are_not_added_up(box):
    root, data = box
    put(root, data, "ACME/PO.pdf", [po_doc(items=ONE)])
    put(root, data, "ACME/ci.pdf", [factory_doc("공장CI", items=(("ACMEA-00000001", "", "10", ""),))])
    put(root, data, "ACME/ci2.pdf", [factory_doc("공장CI", items=(("ACMEA-00000001", "", "7", ""),))])
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert read_ledger(data) == [] and "여러 장인데 내용이 다릅니다" in out


def test_broken_shipment_does_not_quietly_give_its_customer_cidn_to_another_shipment():
    """정상 출하 10개와, CI 10 / DN 8 로 어긋난 출하가 있고 고객 CI 는 10개 한 장. 어느 출하의 것인지 모른다."""
    from archive.matching import ShipLine, Shipment
    good = ship("DN-1", lines=(("ACMEA-00000001", "10", "", ""),))
    bad = Shipment("DN-2", "ORD-1", "2026-03-05", "2026-03-25", [ShipLine("ACMEA-00000001", D(8))], "공장 CI 와 DN 의 수량이 다름",
                   [ShipLine("ACMEA-00000001", D(10))])
    done, problems = match([po(lines=(("0120A001", "30", ""),))], [good, bad], [cidn(day="2026-03-26", lines=(("0120A001", "10"),))])
    assert done == []


def test_customer_cidn_with_a_po_number_nobody_has_blocks_the_po_it_could_belong_to():
    """고객 CI 의 PO번호를 잘못 읽었거나 「Rev.1」이 붙었다. 그 PO 를 「출하 0」으로 넣으면 틀린다."""
    done, problems = match([po()], [], [cidn("PO-1001 Rev.1")])
    assert done == [] and any("PO-1" in p.what and "PO번호" in p.why for p in problems)
    done, problems = match([po()], [], [cidn("PO-9", lines=(("0999Z999", "3"),))])       # 품목이 전혀 다른 고객 CI 는 이 PO 것이 아니다
    assert len(done) == 1 and any("고객 CI" in p.what for p in problems)


def test_two_invoices_on_one_day_are_two_shipments_and_an_unlabelled_copy_is_not_guessed(box):
    root, data = box
    ten = (("0120A001", "10"),)
    put(root, data, "ACME/PO.pdf", [po_doc(items=ONE)])
    put(root, data, "ACME/ci1.pdf", [cidn_doc("고객CI", items=ten, number="CI-001")])
    put(root, data, "ACME/ci2.pdf", [cidn_doc("고객CI", items=ten, number="CI-002")])       # 같은 날 · 같은 수량 · 다른 송장
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    assert shipped(data) == [("PO-1001", "0120A001", D(20))]


def test_same_customer_ci_read_once_with_and_once_without_its_number_is_not_counted_twice(box):
    root, data = box
    ten = (("0120A001", "10"),)
    put(root, data, "ACME/PO.pdf", [po_doc(items=ONE)])
    put(root, data, "ACME/ci.pdf", [cidn_doc("고객CI", items=ten, number="CI-001")])
    put(root, data, "ACME/scan.pdf", [cidn_doc("고객CI", day="", items=ten, number="")])     # 번호 · 날짜를 못 읽은 사본일 수도, 다른 출하일 수도
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert read_ledger(data) == [] and "사본인지 다른 출하인지" in out


def test_same_po_number_in_another_customer_folder_never_touches_the_first_customers_lines(box):
    root, data = box
    complete_order(root, data, "ACME", "PO-1001")
    put(root, data, "BETA/PO.pdf", [po_doc("PO 1001", items=(("0999B777", "Other", "3", "1.00"),), customer="Beta")])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    before = [vars(r).copy() for r in read_ledger(data)]
    out = run(data, "apply", "BETA")
    assert [vars(r) for r in read_ledger(data)] == before
    assert "같은 PO번호" in out and "ACME" in out and "못 넣은 것 1건" in out
    run(data, "apply", "ACME")
    assert [vars(r) for r in read_ledger(data)] == before


def test_po_of_the_main_program_with_other_items_is_not_filled_with_our_codes(box):
    root, data = box
    old = [Row("1001", "OTHER", date(2026, 1, 5), 1, "0777X001", "", "", D(2), D(0), D(2), "", "", "", "", OPEN),
           Row("100-11", "THIRD", date(2026, 1, 6), 1, "0888Y001", "", "", D(2), D(0), D(2), "", "", "", "", OPEN)]
    ledger_path(data).parent.mkdir(parents=True)
    write_ledger(ledger_path(data), old)
    complete_order(root, data, "ACME", "1001-1")
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    rows = read_ledger(data)
    assert [(r.po_no, r.factory, r.factory_order) for r in rows[:2]] == [("1001", "", ""), ("100-11", "", "")], out
    assert "품목이 달라" in out


# ---- 있는 값을 망가뜨리던 길 ----
def test_cells_filled_in_later_survive_another_apply(box):
    """수량이 같아 공장 코드를 못 가린 PO: 나중에 사람(또는 지금 프로그램)이 공장 코드 · 공장 PO 번호를 채웠다. 다시 넣어도 지워지지 않는다."""
    root, data = box
    same = (("0120A001", "A", "12", ""), ("0120A002", "B", "12", ""))
    put(root, data, "ACME/PO.pdf", [po_doc(items=same)])
    put(root, data, "ACME/dn.pdf", [factory_doc("공장DN", order="", items=(("ACMEA-00000001", "", "12", ""), ("ACMEB-00000002", "", "12", "")))])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    rows = read_ledger(data)
    assert [r.factory for r in rows] == ["", ""]
    for r, value in zip(rows, ("ACMEA-00000001", "ACMEB-00000002")):
        r.factory, r.factory_order, r.tp = value, "140000000042", "Q-9"
    write_ledger(ledger_path(data), rows)
    run(data, "apply", "ACME")
    run(data, "apply", "--all")
    assert [(r.factory, r.factory_order, r.tp, r.shipped) for r in read_ledger(data)] == [
        ("ACMEA-00000001", "140000000042", "Q-9", D(12)), ("ACMEB-00000002", "140000000042", "Q-9", D(12))]


def test_po_we_put_in_and_can_no_longer_stand_behind_is_taken_out(box):
    root, data = box
    ten = (("0120A001", "Coolant unit", "10", ""),)
    put(root, data, "ACME/a/PO.pdf", [po_doc("PO-1", items=ten)])
    put(root, data, "ACME/b/PO.pdf", [po_doc("PO-2", day="2026-03-02", items=ten)])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    assert len(read_ledger(data)) == 2
    put(root, data, "ACME/dn.pdf", [factory_doc("공장DN", items=(("ACMEA-00000001", "", "10", ""),))])     # 어느 PO 의 출하인지 모른다
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert read_ledger(data) == [] and "PO누적에서 뺐습니다" in out and "PO-1" in out and "PO-2" in out, out
    assert list((work_dir(data) / "백업").glob("PO누적_*.xlsx"))


def test_po_whose_number_was_corrected_does_not_leave_the_old_number_behind(box):
    root, data = box
    path = put(root, data, "ACME/PO.pdf", [po_doc("PO-1OO1")])                     # O 로 잘못 읽음
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    target = read_path(data, fingerprint(path))
    target.write_text(target.read_text(encoding="utf-8").replace("PO-1OO1", "PO-1001"), encoding="utf-8")
    run(data, "apply", "ACME")
    assert {r.po_no for r in read_ledger(data)} == {"PO-1001"}


def test_code_table_rows_with_a_memo_or_a_blank_factory_code_are_respected(box):
    root, data = box
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "공장코드"
    ws.append(CODE_COLUMNS)
    ws.append([None, "0120A002", None, None, None, None, None, None, None, "공장에 물어볼 것"])      # 품목코드만 있고 공장 코드는 빈 줄
    ws.append([None, None, None, None, None, None, None, None, None, "여기부터 2027년"])            # 메모만 있는 줄
    wb.save(data / CODE_FILE)
    complete_order(root, data)
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    cells = [[c.value for c in r] for r in openpyxl.load_workbook(data / CODE_FILE).worksheets[0].iter_rows(min_row=2)]
    assert cells[0][:4] == [None, "0120A002", "ACMEB", "ACMEB-00000002"] and cells[0][9] == "공장에 물어볼 것"      # 빈 칸을 채운다(줄을 또 만들지 않는다)
    assert cells[1] == [None] * 9 + ["여기부터 2027년"]                                              # 남의 메모 줄에 겹쳐 적지 않는다
    assert cells[2][:4] == [None, "0120A001", "ACMEA", "ACMEA-00000001"] and cells[2][9] is None
    assert len(load_codes(data / CODE_FILE)) == 2 and len(cells) == 3


# ---- 끊겼을 때 ----
def test_record_files_open_elsewhere_stop_before_anything_is_written(box):
    root, data = box
    put(root, data, "ACME/PO.pdf", [po_doc()])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    complete_order(root, data)
    run(data, "scan", str(root))
    before = ledger_path(data).read_bytes()
    with open(work_dir(data) / "기록.csv", "r+b"):
        out = run(data, "apply", "ACME")
        assert code(data, "apply", "ACME") == 1
    assert out.startswith("멈춤:") and "기록.csv" in out and ledger_path(data).read_bytes() == before
    assert not (data / CODE_FILE).exists()
    run(data, "apply", "ACME")
    assert [r.shipped for r in read_ledger(data)] == [D(10), D(4)]


def test_a_failure_while_writing_the_code_table_still_remembers_the_po_as_ours(box, monkeypatch):
    root, data = box
    complete_order(root, data)
    run(data, "scan", str(root))
    import archive.work as work

    def boom(*a, **k):
        raise PermissionError("공장코드.xlsx")
    monkeypatch.setattr(work, "add_codes", boom)
    out = run(data, "apply", "ACME")
    assert out.startswith("멈춤:") and "Traceback" not in out
    monkeypatch.undo()
    put(root, data, "ACME/extra.pdf", [], state="해당 없음")
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert "공장코드: 2개를 넣었습니다" in out and len(read_ledger(data)) == 2
    assert "PO-1001" in (work_dir(data) / "기록.csv").read_text(encoding="utf-8-sig")


# ---- 죽던 경우 · 검사 ----
@pytest.mark.parametrize("change, word", [
    ({"숫자표기": ["1,234.56"]}, "숫자표기"), ({"발주일": "2026-13-45"}, "발주일"), ({"PO번호": "-"}, "PO번호"),
])
def test_check_refuses_odd_values_without_dying(box, change, word):
    root, data = box
    path = put(root, data, "ACME/PO.pdf", [dict(po_doc(), **change)])
    run(data, "scan", str(root))
    out = run(data, "check", str(read_path(data, fingerprint(path))))
    assert word in out and "고쳐야 할 파일 1개" in out and "Traceback" not in out
    assert "고쳐야" in run(data, "apply", "ACME")


@pytest.mark.parametrize("line", ["²", "0", "-1", "1.5"])
def test_check_refuses_odd_line_numbers(box, line):
    root, data = box
    doc = po_doc()
    doc["품목"][0]["줄"] = line
    path = put(root, data, "ACME/PO.pdf", [doc])
    run(data, "scan", str(root))
    assert "'줄'" in run(data, "check", str(read_path(data, fingerprint(path))))
    assert "고쳐야" in run(data, "apply", "ACME")


def test_unreadable_without_a_reason_and_zero_quantity_po_lines_are_refused(box):
    root, data = box
    a = put(root, data, "ACME/x.pdf", [])
    target = read_path(data, fingerprint(a))
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(json.dumps({"지문": fingerprint(a), "파일": "ACME/x.pdf", "읽기상태": "읽지 못함", "읽지못한이유": None, "서류": []}), encoding="utf-8")
    b = put(root, data, "ACME/PO.pdf", [po_doc(items=(("0120A001", "A", "0", ""),))])
    out = run(data, "check", str(target), str(read_path(data, fingerprint(b))))
    assert "읽지못한이유" in out and "수량이 0" in out and "고쳐야 할 파일 2개" in out


def test_zero_quantity_lines_on_a_delivery_note_are_left_aside(box):
    """공장 DN 에 이번에 나가지 않은 품목이 출하 0 으로 함께 적혀 있다 — 그 줄은 없는 것으로 본다."""
    root, data = box
    three = (("0120A001", "A", "10", ""), ("0120A002", "B", "4", ""), ("0120A003", "C", "6", ""))
    put(root, data, "ACME/PO.pdf", [po_doc(items=three)])
    put(root, data, "ACME/dn.pdf", [factory_doc("공장DN", items=(("ACMEA-00000001", "", "10", ""), ("ACMEB-00000002", "", "0", ""), ("ACMEC-00000003", "", "0", "")))])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    assert [(r.shipped, r.factory) for r in read_ledger(data)] == [(D(10), "ACMEA-00000001"), (D(0), ""), (D(0), "")]


def test_show_explains_instead_of_dying(box, tmp_path):
    root, data = box
    fake = tmp_path / "old.xlsx"
    fake.write_bytes(b"not a zip")
    for target in (fake, tmp_path / "없는 파일.xlsx"):
        out = run(data, "show", str(target))
        assert "Traceback" not in out and ("열 수 없습니다" in out or "찾을 수 없습니다" in out)


# ---- 명령 ----
def test_customers_can_be_called_by_number_and_unknown_names_are_an_error(box):
    root, data = box
    put(root, data, "(주)A&B/PO.pdf", [po_doc("PO-7", customer="A and B")])
    put(root, data, "ACME/PO.pdf", [po_doc()])
    run(data, "scan", str(root))
    status = run(data, "status")
    assert "#1 (주)A&B" in status and "#2 ACME" in status
    assert "없습니다" in run(data, "next", "없는고객") and "모두 읽고" not in run(data, "next", "없는고객")
    assert code(data, "apply", "없는고객") == 1
    out = run(data, "apply", "#1")
    assert "[(주)A&B]" in out and {r.po_no for r in read_ledger(data)} == {"PO-7"}
    assert "[ACME]" in run(data, "apply", "acme")                               # 대소문자만 다른 이름은 그 고객이다


def test_files_right_under_the_archive_folder_have_no_customer(box):
    root, data = box
    put(root, data, "loose PO.pdf", [po_doc()])
    put(root, data, "ACME/PO.pdf", [po_doc("PO-2")])
    run(data, "scan", str(root))
    out = run(data, "apply", "--all")
    assert {r.po_no for r in read_ledger(data)} == {"PO-2"} and "고객 폴더 안에 있지 않아" in out


def test_scan_refuses_the_data_folder_and_folders_around_it(box):
    root, data = box
    for bad in (data, data.parent):
        assert "자료 폴더" in run(data, "scan", str(bad)) and not (work_dir(data) / "목록.csv").exists()


def test_status_notices_a_reading_that_changed_after_it_was_put_in(box):
    root, data = box
    path = put(root, data, "ACME/PO.pdf", [po_doc()])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    assert "넣음 2026-11-29 10:00" in run(data, "status") and "다시 넣으세요" not in run(data, "status")
    target = read_path(data, fingerprint(path))
    target.write_text(target.read_text(encoding="utf-8").replace("Coolant unit", "Coolant unit 2"), encoding="utf-8")
    assert "다시 넣으세요" in run(data, "status")


def test_customer_without_a_short_name_is_told(box):
    root, data = box
    wb = openpyxl.Workbook()
    wb.active.append(["약칭", "고객명에 들어가는 글자"])
    wb.active.append(["OTHER", "Other Company"])
    wb.save(data / "고객표.xlsx")
    put(root, data, "ACME/PO.pdf", [po_doc()])
    run(data, "scan", str(root))
    assert "고객표에 맞는 약칭이 없어" in run(data, "apply", "ACME")


def test_very_large_po_gives_up_quickly_instead_of_hanging():
    import time
    n = 150
    lines = tuple((f"0120{i:04d}", str(1000 + i), "") for i in range(n))
    big = ship(lines=tuple((f"ACME{i:04d}-00000001", str(1000 + i), "", "") for i in range(n)))
    start = time.time()
    done, problems = match([po(lines=lines)], [big], [])
    assert time.time() - start < 20
    assert done == [] or all(l.shipped == l.ordered for l in done[0].lines)


def test_unnumbered_copy_dated_like_the_numbered_invoice_is_its_copy(box):
    """송장 번호가 적힌 고객 CI 와, 번호는 못 읽었지만 날짜가 같은 사본. 한 출하로 센다(의심하지 않는다)."""
    root, data = box
    ten = (("0120A001", "10"),)
    put(root, data, "ACME/PO.pdf", [po_doc(items=ONE)])
    put(root, data, "ACME/ci.pdf", [cidn_doc("고객CI", day="2026-03-21", items=ten, number="CI-001")])
    put(root, data, "ACME/ci scan.pdf", [cidn_doc("고객CI", day="2026-03-21", items=ten, number="")])
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert shipped(data) == [("PO-1001", "0120A001", D(10))] and "사본인지" not in out
