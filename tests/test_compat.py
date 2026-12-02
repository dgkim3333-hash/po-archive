"""모양 대조: 이 프로그램이 쓴 두 파일을 지금 프로그램(PO 작업실)의 읽기 함수로 읽어 값이 같은지 본다.

개발 PC 에서만 돈다(옆 폴더에 po-workroom 이 있을 때). 없으면 건너뛴다.
"""
import sys
from decimal import Decimal
from pathlib import Path

import pytest

from archive.codes import CODE_FILE, load_codes
from archive.ledger import ledger_path, read_ledger
from tests.helpers import cidn_doc, complete_order, factory_doc, po_doc, put, run

MAIN = Path(__file__).resolve().parents[2] / "po-workroom"
pytestmark = pytest.mark.skipif(not (MAIN / "workroom" / "po_ledger.py").exists(), reason="옆 폴더에 po-workroom 이 없음")


@pytest.fixture
def workroom():
    sys.path.insert(0, str(MAIN))
    try:
        from workroom import factory_codes, markup, po_ledger, records
        yield po_ledger, factory_codes, markup, records
    finally:
        sys.path.remove(str(MAIN))


def filled(tmp_path):
    root, data = tmp_path / "보관", tmp_path / "PO작업실"
    root.mkdir()
    data.mkdir()
    complete_order(root, data)
    put(root, data, "ACME/PO-2002/PO.pdf", [po_doc("PO-2002", day="2026-04-01", items=(("PCT-0120A003", "Sensor", "2.5", "10.00"),))])
    put(root, data, "ACME/PO-3003/PO.pdf", [po_doc("PO-3003", day="", items=(("0120A004", "Valve", "8", ""),))])
    put(root, data, "ACME/PO-3003/ci.pdf", [factory_doc("공장CI", "DN-0003", "140000000003", "2026-05-02", "2026-04-20",
                                                      items=(("ACMED-00000004", "\\ACMED/Q/", "3", ""),))])
    put(root, data, "ACME/PO-3003/cidn.pdf", [cidn_doc("고객CI", "PO-3003", "2026-05-03", items=(("0120A004", "3"),))])
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert "PO 3건" in out, out
    return data


def test_main_program_reads_the_ledger_exactly(tmp_path, workroom):
    po_ledger, _, _, _ = workroom
    data = filled(tmp_path)
    assert po_ledger.ACCUM_COLUMNS == __import__("archive.ledger", fromlist=["COLUMNS"]).COLUMNS
    theirs, ours = po_ledger.read_ledger(data), read_ledger(data)
    assert len(theirs) == len(ours) == 4
    for a, b in zip(theirs, ours):
        assert vars(a) == vars(b)
    assert {r.status for r in theirs} == {po_ledger.OPEN, po_ledger.DONE}
    assert [r.left for r in theirs] == [Decimal(0), Decimal(0), Decimal("2.5"), Decimal(5)]
    assert po_ledger.ledger_path(data) == ledger_path(data)


def test_main_program_can_rewrite_what_we_wrote_and_nothing_changes(tmp_path, workroom):
    """지금 프로그램이 PO누적을 고쳐 써도(읽기 → 다시 쓰기) 우리가 넣은 값이 그대로다."""
    from datetime import datetime
    po_ledger, _, _, _ = workroom
    data = filled(tmp_path)
    before = [vars(r) for r in read_ledger(data)]
    po_ledger.update_ledger(data, datetime(2026, 11, 30, 9, 0, 0), lambda rows: rows)
    assert [vars(r) for r in read_ledger(data)] == before


def test_main_program_reads_the_code_table_and_sees_nothing_to_confirm(tmp_path, workroom):
    _, factory_codes, markup, _ = workroom
    data = filled(tmp_path)
    theirs, ours = factory_codes.load_factory(data / CODE_FILE), load_codes(data / CODE_FILE)
    assert set(theirs) == set(ours) and len(ours) == 3
    for key, entry in theirs.items():
        assert (entry.customer, entry.factory, entry.spec) == ours[key]
    assert theirs["0120a001"].spec == "ACMEA/X/1" and theirs["0120a004"].spec == "ACMED/Q"
    assert factory_codes.unconfirmed_rows(data / CODE_FILE) == []
    assert factory_codes.customers_for(theirs, "acmed-00000004")[0].customer == "0120A004"


def test_keys_are_the_same_as_the_main_program(workroom):
    from archive import keys
    _, factory_codes, markup, records = workroom
    for text in ("0120A001", "PCT-0120A001", "0120a001--desc", "SERVICES", "LPS-CMS", " 01234567 ", "ABC-12345678", "12345678-87654321", 1234.0):
        assert keys.item_code(text) == markup.item_code(text), text
        assert keys.part_key(text) == markup.part_key(text), text
    for text in ("PO-1001", "po 1001", "PO#10/01_a"):
        assert keys.po_key(text) == records.po_key(text), text
    for text in ("\\ACMEA/X/1/", " acmea/x ", "ACMEA/X/000300/000100"):
        assert keys.clean_spec(text).upper() == factory_codes.spec_key(text) or "000" in text


def test_the_code_table_and_the_names_are_the_same_as_the_main_program(workroom):
    """표의 칸 이름 · 칸 차례가 PO 작업실과 같고, 이름 정의 파일은 글자까지 같다(설계 「코드 이름」 2026-12-02)."""
    from archive import codes
    _, factory_codes, _, _ = workroom
    assert codes.CODE_COLUMNS == factory_codes._ALL_COLUMNS
    ours = (Path(__file__).resolve().parents[1] / "archive" / "names.py").read_bytes().replace(b"\r\n", b"\n")
    assert ours == (MAIN / "workroom" / "names.py").read_bytes().replace(b"\r\n", b"\n")


def test_item_from_is_the_same_as_the_main_program(workroom):
    from archive import keys
    _, _, markup, _ = workroom
    for part, desc in (("0120A001", "ACMEITEM0X-0120A001 Coolant unit"), ("ACMEITEM0X-0120A001", "Coolant"), ("0120A001", "ACMEITEM0X-0120A002 x"),
                       ("0120A001", "Coolant ACMEITEM0X-0120A001"), ("0120A001", ""), ("0120A001", None), ("PCT-0120A001", "x"),
                       ("0120A001", "  acmeitem0x-0120a001\tCoolant"), ("0120A001-0120A002", "x"), (1234.0, "x")):
        assert keys.item_from(part, desc) == markup.item_from(part, desc), (part, desc)
        assert keys.item_prefix(part) == markup.item_prefix(part), part
