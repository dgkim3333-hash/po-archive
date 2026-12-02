"""일부러 망가뜨려 보기(2026-11-29)에서 시험이 잡지 못한 규칙들을 지키는 시험. 가짜(ACME) 자료."""
import csv
from datetime import date
from decimal import Decimal

import openpyxl
import pytest

from archive import keys
from archive.codes import CODE_FILE, add_codes, load_codes
from archive.ledger import OPEN, Row, ledger_path, read_ledger, write_ledger
from archive.matching import ShipLine, Shipment, match
from archive.store import fingerprint, read_path, work_dir
from tests.helpers import NOW, cidn_doc, code, complete_order, factory_doc, po_doc, put, run
from tests.test_matching import cidn, one, po, ship

D = Decimal


@pytest.fixture
def box(tmp_path):
    root, data = tmp_path / "보관", tmp_path / "PO작업실"
    root.mkdir()
    data.mkdir()
    return root, data


# ---- 숫자 ----
def test_numbers_are_read_exactly_in_both_styles_and_odd_ones_are_refused():
    assert keys.number("1.234,50", keys.EU, "수량") == D("1234.50") and keys.number("12,000", keys.EU, "수량") == D("12.000")
    assert keys.number("1,234.50", keys.US, "수량") == D("1234.50") and keys.number("12,000", keys.US, "수량") == D("12000")
    for bad, style in (("1,5,0", keys.US), ("12.5.1", keys.EU), ("0,500", keys.US), ("-3", keys.US), ("", keys.US), ("12 EA", keys.US)):
        with pytest.raises(keys.NumberError):
            keys.number(bad, style, "수량")
    with pytest.raises(keys.NumberError):
        keys.number(12, keys.US, "수량")                          # 따옴표 없는 숫자는 받지 않는다(글자 그대로 적어야 한다)


def test_european_quantity_decides_the_match(box):
    """공장 서류의 「1.000」은 천 개다. 1 로 읽으면 주문 1,000개의 PO 에 1개만 나간 것으로 들어간다."""
    root, data = box
    put(root, data, "ACME/PO.pdf", [po_doc(items=(("0120A001", "Bolt", "1,000", "1.00"),))])
    put(root, data, "ACME/ci.pdf", [factory_doc("공장CI", items=(("ACMEA-00000001", "", "1.000", "0,70"),))])
    put(root, data, "ACME/cidn.pdf", [cidn_doc(items=(("0120A001", "1,000"),))])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    assert [(r.ordered, r.shipped, r.left) for r in read_ledger(data)] == [(D(1000), D(1000), D(0))]


# ---- 짝 맞추기 ----
def test_same_customer_cidn_given_twice_is_counted_once():
    out = one(match([po()], [ship()], [cidn(), cidn()]))
    assert [l.shipped for l in out.lines] == [D(10), D(4)]


def test_first_factory_code_seen_on_a_line_is_kept_and_the_other_is_reported():
    a = ship("DN-1", lines=(("ACMEA-00000001", "6", "", ""),))
    b = ship("DN-2", day="2026-04-02", lines=(("ACMEZ-00000009", "4", "", ""),))
    out = one(match([po()], [a, b], [cidn(lines=(("0120A001", "6"),)), cidn(day="2026-04-03", lines=(("0120A001", "4"),))]))
    assert out.lines[0].factory == "ACMEA-00000001" and out.lines[0].shipped == D(10)
    assert any("ACMEZ-00000009" in n and "먼저 것" in n for n in out.notes)


def test_po_that_already_has_another_factory_order_is_not_a_candidate():
    """PO-1 은 ORD-1 로 다 나갔다(남은 4개 줄은 아직). 고객 CI 가 없는 ORD-2 출하(4개)는 PO-1 이 아니라 PO-2 다."""
    first = ship("DN-1", "ORD-1", lines=(("ACMEA-00000001", "10", "", ""),))
    other = ship("DN-2", "ORD-2", day="2026-04-02", lines=(("ACMEB-00000002", "4", "", ""),))
    done, problems = match([po("PO-1"), po("PO-2", day="2026-03-02", lines=(("0120A002", "4", ""),))], [first, other],
                           [cidn("PO-1", lines=(("0120A001", "10"),))])
    assert problems == []
    by = {p.po_no: p for p in done}
    assert by["PO-2"].lines[0].shipped == D(4) and by["PO-2"].factory_order == "ORD-2" and by["PO-1"].lines[1].shipped == D(0)


def test_factory_order_and_customer_cidn_pointing_at_different_pos_leave_both_out():
    lines = (("0120A001", "5", ""), ("0120A002", "7", ""))
    s1 = ship("DN-1", "ORD-1", lines=(("ACMEA-00000001", "5", "", ""),))
    s2 = ship("DN-2", "ORD-1", day="2026-04-02", lines=(("ACMEB-00000002", "7", "", ""),))
    done, problems = match([po("PO-1", lines=lines), po("PO-2", day="2026-03-02", lines=lines)], [s1, s2],
                           [cidn("PO-1", lines=(("0120A001", "5"),)), cidn("PO-2", day="2026-04-03", lines=(("0120A002", "7"),))])
    assert done == [] and any("ORD-1" in p.why and "PO-1" in p.why and "PO-2" in p.why for p in problems)


def test_known_code_does_not_put_more_on_its_line_than_is_left():
    first = ship("DN-1", lines=(("ACMEA-00000001", "8", "", ""),))
    more = ship("DN-2", day="2026-04-02", lines=(("ACMEA-00000001", "5", "", ""),))       # 남은 2개인데 5개
    done, problems = match([po()], [first, more], [cidn(lines=(("0120A001", "8"),))])
    assert done == [] and any("DN-2" in p.what for p in problems)


def test_customer_ci_and_dn_of_one_shipment_with_different_dates_are_one_shipment(box):
    root, data = box
    put(root, data, "ACME/PO.pdf", [po_doc()])
    put(root, data, "ACME/ci.pdf", [cidn_doc("고객CI", day="2026-03-21", number="CI-1")])
    put(root, data, "ACME/dn.pdf", [cidn_doc("고객DN", day="2026-03-23", number="DN-1")])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    assert [(r.shipped, r.left) for r in read_ledger(data)] == [(D(10), D(0)), (D(4), D(0))]


def test_copies_of_one_customer_ci_count_once_but_two_invoices_count_twice(box):
    root, data = box
    half = (("0120A001", "5"),)
    put(root, data, "ACME/PO.pdf", [po_doc()])
    put(root, data, "ACME/ci.pdf", [cidn_doc("고객CI", day="2026-03-21", items=half, number="CI-1")])
    put(root, data, "ACME/ci copy.pdf", [cidn_doc("고객CI", day="2026-03-21", items=half, number="CI-1")])       # 같은 송장의 사본
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    assert read_ledger(data)[0].shipped == D(5)
    put(root, data, "ACME/ci2.pdf", [cidn_doc("고객CI", day="2026-04-11", items=half, number="CI-2")])           # 다른 송장(둘째 출하)
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    assert read_ledger(data)[0].shipped == D(10)


# ---- 읽은 내용 검사 ----
def test_check_catches_a_wrong_fingerprint_and_odd_letters_in_a_factory_code(box):
    root, data = box
    a = put(root, data, "ACME/PO.pdf", [po_doc()])
    target = read_path(data, fingerprint(a))
    target.write_text(target.read_text(encoding="utf-8").replace(fingerprint(a), "0000000000000000"), encoding="utf-8")
    b = put(root, data, "ACME/ci.pdf", [factory_doc(items=(("ACMEA-0000000１", "", "10", ""),))])                  # 전각 숫자가 섞임
    out = run(data, "check", str(target), str(read_path(data, fingerprint(b))))
    assert "'지문' 이 파일 이름" in out and "영문 · 숫자 · 기호가 아닌 글자" in out and "고쳐야 할 파일 2개" in out


# ---- 두 파일에 넣기 ----
def test_po_the_main_program_has_shipped_is_never_rewritten(box):
    root, data = box
    put(root, data, "ACME/PO.pdf", [po_doc()])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")                                                    # 이 프로그램이 넣은 PO(출하 0)
    with open(data / "출하기록.csv", "w", encoding="utf-8-sig", newline="") as f:      # 그 뒤 지금 프로그램이 이 PO 를 출하했다
        csv.writer(f).writerows([["일시", "PO번호", "회차", "파트넘버", "수량", "파일", "공장서류"], ["2026-11-30 09:00:00", "PO-1001", "1", "0120A001", "3", "x", ""]])
    rows = read_ledger(data)
    rows[0].shipped, rows[0].left = D(3), D(7)
    write_ledger(ledger_path(data), rows)
    put(root, data, "ACME/ci.pdf", [factory_doc("공장CI")])
    put(root, data, "ACME/cidn.pdf", [cidn_doc()])
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    after = read_ledger(data)
    assert [(r.shipped, r.left) for r in after] == [(D(3), D(7)), (D(0), D(4))], out      # 수량은 지금 프로그램의 것 그대로
    assert after[0].factory == "ACMEA-00000001" and "빈 칸만 채웠습니다" in out            # 빈 칸만 채운다


def test_factory_order_already_in_the_ledger_is_kept_and_the_difference_is_told(box):
    root, data = box
    old = [Row("PO-1001", "ACME", date(2026, 3, 1), 1, "0120A001", "", "", D(10), D(0), D(10), "", "140000009999", "", "", OPEN),
           Row("PO-1001", "ACME", date(2026, 3, 1), 2, "0120A002", "", "", D(4), D(0), D(4), "", "140000009999", "", "", OPEN)]
    ledger_path(data).parent.mkdir(parents=True)
    write_ledger(ledger_path(data), old)
    complete_order(root, data)
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert {r.factory_order for r in read_ledger(data)} == {"140000009999"}
    assert "140000009999" in out and "140000000001" in out and "바꾸지 않았습니다" in out


def test_rewriting_our_own_po_keeps_what_the_main_program_wrote_in_tp_and_keyin(box):
    root, data = box
    put(root, data, "ACME/PO.pdf", [po_doc()])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    rows = read_ledger(data)
    rows[0].tp, rows[0].keyin = "Q-77", "키인_PO-1001.xlsx"                          # 지금 프로그램이 TP · 키인 파일을 적었다
    write_ledger(ledger_path(data), rows)
    put(root, data, "ACME/ci.pdf", [factory_doc("공장CI")])
    put(root, data, "ACME/cidn.pdf", [cidn_doc()])
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    after = read_ledger(data)
    assert (after[0].tp, after[0].keyin, after[0].shipped) == ("Q-77", "키인_PO-1001.xlsx", D(10))


def test_files_open_in_excel_stop_everything_before_anything_is_written(box):
    root, data = box
    complete_order(root, data)
    run(data, "scan", str(root))
    add_codes(data / CODE_FILE, [("0999Z999", "ACMEX-00000000", "", "", "시험", "시험")], NOW, work_dir(data) / "백업")
    before = (data / CODE_FILE).read_bytes()
    with open(data / CODE_FILE, "r+b"):                                            # 엑셀이 쥐고 있는 것처럼
        out = run(data, "apply", "ACME")
        assert code(data, "apply", "ACME") == 1
    assert out.startswith("멈춤:") and "열려 있습니다" in out and "공장코드.xlsx" in out
    assert not ledger_path(data).exists() and (data / CODE_FILE).read_bytes() == before


def test_problems_of_other_customers_stay_in_the_list(box):
    root, data = box
    put(root, data, "ACME/x.pdf", [], state="읽지 못함", why="흐림")
    put(root, data, "BETA/y.pdf", [], state="읽지 못함", why="열리지 않음")
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    run(data, "apply", "BETA")
    run(data, "apply", "ACME")
    out = run(data, "left")
    assert "못 넣은 것 2건" in out and "[ACME]" in out and "[BETA]" in out


def test_blank_spec_in_the_table_is_filled_and_the_table_is_backed_up_first(box):
    root, data = box
    add_codes(data / CODE_FILE, [("0120A001", "ACMEA-00000001", "", "", "시험", "시험")], NOW, work_dir(data) / "백업")
    backups = set((work_dir(data) / "백업").glob("공장코드_*.xlsx")) if (work_dir(data) / "백업").exists() else set()
    old = (data / CODE_FILE).read_bytes()
    complete_order(root, data)
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert load_codes(data / CODE_FILE)["0120a001"] == ("0120A001", "ACMEA-00000001", "ACMEA/X/1") and "사양 코드 1칸을 채웠습니다" in out
    new = set((work_dir(data) / "백업").glob("공장코드_*.xlsx")) - backups
    assert len(new) == 1 and next(iter(new)).read_bytes() == old                  # 넣기 전의 표가 그대로 백업에 있다


def test_ledger_with_a_changed_header_stops_instead_of_being_rewritten(box):
    root, data = box
    ledger_path(data).parent.mkdir(parents=True)
    wb = openpyxl.Workbook()
    wb.active.title = "PO누적"
    wb.active.append(["PO번호", "고객", "발주일", "줄", "품목"])
    wb.save(ledger_path(data))
    before = ledger_path(data).read_bytes()
    complete_order(root, data)
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert out.startswith("멈춤:") and "머리글" in out and ledger_path(data).read_bytes() == before
    assert not (data / CODE_FILE).exists()                                          # 공장코드도 넣지 않는다


def test_scan_refuses_the_work_folder_as_the_archive(box):
    root, data = box
    (work_dir(data) / "읽음").mkdir(parents=True)
    assert "자료 폴더" in run(data, "scan", str(work_dir(data)))
    assert "찾을 수 없습니다" in run(data, "scan", str(root / "없는 폴더"))


def test_broken_shipment_object_is_never_paired():
    broken = Shipment("DN-1", "ORD-1", "2026-03-05", "2026-03-20", [ShipLine("ACMEA-00000001", D(10))], "공장 CI 와 DN 의 수량이 다름",
                      [ShipLine("ACMEA-00000001", D(9))])
    out = one(match([po()], [broken], [cidn(lines=(("0120A001", "10"),))]))
    assert out.lines[0].factory == "" and out.factory_order == ""


# ---- 실제 자료로 돌려 보기(2026-11-29)에서 나온 것 ----
def test_partial_shipment_of_same_quantity_lines_is_told_apart_by_clearly_different_prices():
    """주문 12 · 12 인 두 줄에 8개 · 4개가 왔다(고객 CI 없음). 수량으로는 못 가리지만 단가 차이가 뚜렷하면 비싼 것끼리 · 싼 것끼리."""
    lines = (("0120A001", "12", "9000"), ("0120A002", "12", "2500"))
    s1 = ship("DN-1", lines=(("ACMEB-00000002", "4", "", "1900"), ("ACMEA-00000001", "8", "", "7000")))
    s2 = ship("DN-2", day="2026-03-27", lines=(("ACMEA-00000001", "4", "", "7000"), ("ACMEB-00000002", "8", "", "1900")))
    out = one(match([po(lines=lines)], [s1, s2], []))
    assert [(l.part, l.shipped, l.factory, l.how) for l in out.lines] == [("0120A001", D(12), "ACMEA-00000001", "단가 순서"),
                                                                          ("0120A002", D(12), "ACMEB-00000002", "단가 순서")]


def test_prices_that_are_close_do_not_decide_anything():
    """마크업이 품목마다 달라 단가가 비슷하면 순서가 뒤집힐 수 있다 — 차이가 뚜렷하지 않으면 단가로 가리지 않는다."""
    lines = (("0120A001", "12", "1300"), ("0120A002", "12", "1210"))
    s = ship(lines=(("ACMEA-00000001", "12", "", "1000"), ("ACMEB-00000002", "12", "", "1100")))
    out = one(match([po(lines=lines)], [s], [cidn(lines=(("0120A001", "12"), ("0120A002", "12")))]))
    assert [(l.shipped, l.factory) for l in out.lines] == [(D(12), ""), (D(12), "")]
    done, problems = match([po(lines=lines)], [ship(lines=(("ACMEA-00000001", "8", "", "1000"), ("ACMEB-00000002", "4", "", "1100")))], [])
    assert done == [] and any("어느 줄인지" in p.why for p in problems)


def test_shipments_of_one_factory_order_are_looked_at_together():
    """실제 자료의 모양: 한 주문을 품목 하나씩 따로 출하했다(출하마다 품목 하나 · 수량이 같은 두 줄 · 고객 CI 없음).
    하나씩 보면 어느 줄인지 모르지만, 같은 공장 PO 번호의 출하를 함께 보면 단가로 가려진다."""
    lines = (("0120A001", "12", "19000"), ("0120A002", "12", "6300"))
    s1 = ship("DN-1", "ORD-1", day="2026-08-06", lines=(("ACMEB-00000002", "12", "ACMEB/Y", "2400"),))
    s2 = ship("DN-2", "ORD-1", day="2026-08-07", lines=(("ACMEA-00000001", "12", "ACMEA/X", "8000"),))
    out = one(match([po(lines=lines)], [s1, s2], []))
    assert [(l.shipped, l.factory, l.spec, l.how, l.last_ship) for l in out.lines] == [
        (D(12), "ACMEA-00000001", "ACMEA/X", "단가 순서", "2026-08-07"), (D(12), "ACMEB-00000002", "ACMEB/Y", "단가 순서", "2026-08-07")]
    assert out.factory_order == "ORD-1"
    plain = one(match([po(lines=(("0120A001", "12", ""), ("0120A002", "12", "")))], [s1, s2], []))       # 단가를 모르면 수량만
    assert [(l.shipped, l.factory) for l in plain.lines] == [(D(12), ""), (D(12), "")] and plain.factory_order == "ORD-1"


def test_shipments_with_different_factory_orders_are_not_put_together():
    lines = (("0120A001", "12", "19000"), ("0120A002", "12", "6300"))
    s1 = ship("DN-1", "ORD-1", lines=(("ACMEB-00000002", "12", "", "2400"),))
    s2 = ship("DN-2", "ORD-2", day="2026-03-27", lines=(("ACMEA-00000001", "12", "", "8000"),))
    done, problems = match([po(lines=lines)], [s1, s2], [])
    assert done == []
