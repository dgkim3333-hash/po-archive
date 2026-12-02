"""코드 이름(2026-12-02 대표 결정): 표의 칸은 영어 이름. 옛 칸 이름으로 만든 파일도 읽고, 쓸 때 새 모양으로 바꾼다."""
import csv
from datetime import date
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from archive.codes import CODE_COLUMNS, CODE_FILE, add_codes, load_codes
from archive.ledger import COLUMNS, OPEN, SHEET, ledger_path, read_ledger
from archive.store import work_dir
from archive.work import LOG_COLUMNS, LOG_FILE
from tests.helpers import NOW, complete_order, run

D = Decimal
OLD_PO_COLUMNS = ["PO번호", "고객", "발주일", "줄", "고객 품목코드", "공장 품목코드", "공장 사양 코드", "주문 수량", "출하 수량",
                  "남은 수량", "TP", "공장 주문번호", "키인 파일", "마지막 출하", "상태"]
OLD_CODE_COLUMNS = ["고객 품목코드", "공장 품목코드", "공장 사양 코드", "품명", "출처", "넣은 날", "확인", "메모"]


@pytest.fixture
def box(tmp_path):
    root, data = tmp_path / "보관", tmp_path / "PO작업실"
    root.mkdir()
    data.mkdir()
    return root, data


def head(path: Path, sheet=None) -> list:
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    return [c.value for c in ws[1]]


def test_the_columns_have_the_english_names():
    assert COLUMNS == ["PO번호", "고객", "발주일", "줄", "Item Code", "Factory Code", "Spec Code", "주문 수량", "출하 수량",
                       "남은 수량", "TP", "Factory PO Number", "키인 파일", "마지막 출하", "상태"]
    assert CODE_COLUMNS == ["Item", "Item Code", "Factory Item", "Factory Code", "Spec Code", "품명", "출처", "넣은 날", "확인", "메모"]


def test_new_files_are_written_in_the_new_shape(box):
    root, data = box
    complete_order(root, data)
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    assert head(ledger_path(data), SHEET) == COLUMNS
    assert head(data / CODE_FILE) == CODE_COLUMNS
    rows = list(openpyxl.load_workbook(data / CODE_FILE).worksheets[0].iter_rows(min_row=2, values_only=True))
    assert [r[:5] for r in rows] == [(None, "0120A001", "ACMEA", "ACMEA-00000001", "ACMEA/X/1"),
                                     (None, "0120A002", "ACMEB", "ACMEB-00000002", None)]


def test_a_ledger_with_the_old_headers_is_read_and_rewritten_with_the_new_ones(box):
    root, data = box
    path = ledger_path(data)
    path.parent.mkdir(parents=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET
    ws.append(OLD_PO_COLUMNS)
    ws.append(["PO-0900", "ACME", date(2026, 1, 5), 1, "0120A009", "ACMEZ-00000009", None, 3, 0, 3, None, "140000000009", None, None, OPEN])
    wb.save(path)
    got = read_ledger(data)
    assert [(r.po_no, r.part, r.factory, r.factory_order, r.left) for r in got] == [("PO-0900", "0120A009", "ACMEZ-00000009", "140000000009", D(3))]
    complete_order(root, data)
    run(data, "scan", str(root))
    out = run(data, "apply", "ACME")
    assert "PO 1건(2줄)을 넣었습니다" in out, out
    assert head(path, SHEET) == COLUMNS
    assert [(r.po_no, r.part, r.factory, r.factory_order) for r in read_ledger(data)][0] == ("PO-0900", "0120A009", "ACMEZ-00000009", "140000000009")
    assert len(read_ledger(data)) == 3


def old_table(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "공장코드"
    ws.append(OLD_CODE_COLUMNS)
    ws.append(["0120A009", "ACMEZ-00000009", "ACMEZ/Q", "Old unit", "캡처", "2026-11-17", "확인 필요", "남의 메모"])
    ws.append(["0120A008", None, None, None, None, None, None, "공장에 물어볼 것"])
    ws.column_dimensions["H"].width = 44
    wb.save(path)


def test_an_old_code_table_is_read_as_it_is(box):
    _, data = box
    old_table(data / CODE_FILE)
    before = (data / CODE_FILE).read_bytes()
    assert load_codes(data / CODE_FILE) == {"0120a009": ("0120A009", "ACMEZ-00000009", "ACMEZ/Q")}
    assert (data / CODE_FILE).read_bytes() == before        # 읽기만 해서는 파일이 바뀌지 않는다


def test_an_old_code_table_is_upgraded_when_we_write_to_it(box):
    _, data = box
    path = data / CODE_FILE
    old_table(path)
    report = add_codes(path, [("0120A001", "ACMEA-00000001", "ACMEA/X/1", "Coolant unit", "보관 서류 ACME/PO-1001", "보관 서류로 맞춤")],
                       NOW, work_dir(data) / "백업")
    assert report["added"] == ["0120A001"]
    ws = openpyxl.load_workbook(path).worksheets[0]
    assert [c.value for c in ws[1]] == CODE_COLUMNS
    rows = [list(r) for r in ws.iter_rows(min_row=2, values_only=True)]
    assert rows[0] == [None, "0120A009", "ACMEZ", "ACMEZ-00000009", "ACMEZ/Q", "Old unit", "캡처", "2026-11-17", "확인 필요", "남의 메모"]
    assert rows[1] == [None, "0120A008", None, None, None, None, None, None, None, "공장에 물어볼 것"]     # 있던 줄은 자리만 옮겨진다
    assert rows[2][:6] == [None, "0120A001", "ACMEA", "ACMEA-00000001", "ACMEA/X/1", "Coolant unit"]
    assert ws.column_dimensions["J"].width == 44            # 메모 칸의 너비가 따라간다
    assert len(load_codes(path)) == 2
    assert list((work_dir(data) / "백업").glob("공장코드_*.xlsx"))


def test_nothing_to_add_leaves_an_old_table_untouched(box):
    _, data = box
    path = data / CODE_FILE
    old_table(path)
    before = path.read_bytes()
    report = add_codes(path, [("0120A009", "ACMEZ-00000009", "", "", "시험", "시험")], NOW, work_dir(data) / "백업")
    assert report["same"] == ["0120A009"] and path.read_bytes() == before


def test_the_record_file_keeps_its_old_column_names(box):
    """기록.csv 는 PO 작업실이 옛 칸 이름으로 읽는다(예전 출하분). 이름을 바꾸지 않는다."""
    root, data = box
    assert LOG_COLUMNS[4:6] == ["고객 품목코드", "공장 품목코드"] and "공장 주문번호" in LOG_COLUMNS and "마지막 출하" in LOG_COLUMNS
    complete_order(root, data)
    run(data, "scan", str(root))
    run(data, "apply", "ACME")
    with open(work_dir(data) / LOG_FILE, encoding="utf-8-sig", newline="") as f:
        assert csv.DictReader(f).fieldnames == LOG_COLUMNS


# ---- 2026-12-02 검토에서 나온 것: 엑셀 기능이 있는 표는 모양을 바꾸지 않는다 ----
@pytest.mark.parametrize("kind", ["표 서식", "병합", "필터", "수식"])
def test_a_table_with_excel_features_keeps_its_shape(box, kind):
    from openpyxl.worksheet.table import Table
    _, data = box
    path = data / CODE_FILE
    old_table(path)
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    if kind == "표 서식":
        ws.add_table(Table(displayName="Codes", ref="A1:H3"))
    elif kind == "병합":
        ws["A6"] = "※ 구매팀이 관리하는 표"
        ws.merge_cells("A6:H6")
    elif kind == "필터":
        ws.auto_filter.ref = "A1:H3"
    else:
        ws["J2"] = "=LEN(B2)"
    wb.save(path)
    report = add_codes(path, [("0120A001", "ACMEA-00000001", "ACMEA/X/1", "Coolant unit", "보관 서류 ACME/PO-1001", "보관 서류로 맞춤"),
                              ("0120A008", "ACMEH-00000008", "", "", "보관 서류 ACME/PO-1001", "보관 서류로 맞춤")], NOW, work_dir(data) / "백업")
    assert report["added"] == ["0120A001", "0120A008"]
    ws = openpyxl.load_workbook(path).worksheets[0]
    assert [c.value for c in ws[1]][:8] == OLD_CODE_COLUMNS                     # 머리글도 칸 자리도 그대로
    assert [c.value for c in ws[2]][:8] == ["0120A009", "ACMEZ-00000009", "ACMEZ/Q", "Old unit", "캡처", "2026-11-17", "확인 필요", "남의 메모"]
    assert [c.value for c in ws[3]][:2] == ["0120A008", "ACMEH-00000008"] and ws.cell(3, 8).value == "공장에 물어볼 것"
    if kind == "표 서식":
        assert ws.tables["Codes"].ref == "A1:H3" and [c.name for c in ws.tables["Codes"].tableColumns] == OLD_CODE_COLUMNS
    if kind == "병합":
        assert ws["A6"].value == "※ 구매팀이 관리하는 표"
    got = load_codes(path)
    assert got["0120a001"] == ("0120A001", "ACMEA-00000001", "ACMEA/X/1") and len(got) == 3


def test_widths_and_hidden_columns_follow_their_columns(box):
    _, data = box
    path = data / CODE_FILE
    old_table(path)
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    ws.column_dimensions["A"].width = 18
    dim = ws.column_dimensions["B"]                                             # 엑셀이 저장하면 같은 너비의 칸이 한 묶음(B:C)이 된다
    dim.width, dim.min, dim.max = 26, 2, 3
    ws.column_dimensions["D"].hidden = True
    ws.freeze_panes = "B2"
    wb.save(path)
    add_codes(path, [("0120A001", "ACMEA-00000001", "", "", "시험", "시험")], NOW, work_dir(data) / "백업")
    ws = openpyxl.load_workbook(path).worksheets[0]
    assert [c.value for c in ws[1]] == CODE_COLUMNS
    width, hidden = {}, []
    for dim in ws.column_dimensions.values():
        for n in range(dim.min, dim.max + 1):
            if n <= len(CODE_COLUMNS):
                assert CODE_COLUMNS[n - 1] not in width
                width[CODE_COLUMNS[n - 1]] = dim.width
                if dim.hidden:
                    hidden.append(CODE_COLUMNS[n - 1])
    assert (width["Item Code"], width["Factory Code"], width["Spec Code"], width["메모"]) == (18, 26, 26, 44)
    assert hidden == ["품명"] and ws.freeze_panes == "C2"


def test_factory_item_is_cleared_and_twin_columns_stop(box):
    from archive.codes import CodeError
    _, data = box
    path = data / CODE_FILE
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(CODE_COLUMNS)
    ws.append([None, "0120A009", "STALE", "NODASH", None])
    wb.save(path)
    add_codes(path, [("0120A001", "ACMEA-00000001", "", "", "시험", "시험")], NOW, work_dir(data) / "백업")
    ws = openpyxl.load_workbook(path).worksheets[0]
    assert ws.cell(2, 3).value is None and ws.cell(3, 3).value == "ACMEA"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["고객 품목코드", "공장 품목코드", "Item Code"])
    ws.append(["0120A001", "ACMEA-00000001", None])
    wb.save(path)
    with pytest.raises(CodeError, match="Item Code"):
        load_codes(path)
