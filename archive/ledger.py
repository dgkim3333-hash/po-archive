"""PO누적.xlsx 읽기 · 쓰기. 지금 프로그램(PO 작업실)이 읽고 쓰는 모양 그대로다(15칸 · 시트 이름 · 글자 칸 · 날짜 서식).

모양이 같은지는 개발 PC 의 시험(tests/test_compat.py)이 지금 프로그램의 읽기 함수로 읽어 확인한다.
"""
import os
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from archive.names import FACTORY_CODE, FACTORY_PO, ITEM_CODE, SPEC_CODE, canon

FOLDER = "PO누적"
FILE = "PO누적.xlsx"
SHEET = "PO누적"
COLUMNS = ["PO번호", "고객", "발주일", "줄", ITEM_CODE, FACTORY_CODE, SPEC_CODE, "주문 수량", "출하 수량",
           "남은 수량", "TP", FACTORY_PO, "키인 파일", "마지막 출하", "상태"]
OPEN = "진행 중"
DONE = "출하 완료"
TEXT_COLUMNS = {1, 2, 5, 6, 7, 11, 12, 13, 14, 15}


class LedgerError(Exception):
    """메시지는 사용자에게 그대로 보인다."""


@dataclass
class Row:
    po_no: str
    customer: str
    po_date: "date | str | None"
    line: int
    part: str
    factory: str
    spec: str
    ordered: Decimal
    shipped: Decimal
    left: Decimal
    tp: str
    factory_order: str
    keyin: str
    last_ship: str
    status: str


def ledger_path(data: Path) -> Path:
    return Path(data) / FOLDER / FILE


def _text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value)


def _qty(value) -> Decimal:
    return Decimal(str(value)) if value is not None else Decimal(0)


def _date(value):
    if isinstance(value, datetime):
        return value.date()
    return value if value not in (None, "") else None


def _read(path: Path) -> list[Row]:
    try:
        wb = openpyxl.load_workbook(path)
    except Exception as e:
        raise LedgerError(f"{FILE} 를 열 수 없습니다(망가졌거나 엑셀 파일이 아님: {e}). 대표에게 알려 주세요") from None
    try:
        if SHEET not in wb.sheetnames:
            raise LedgerError(f"{FILE} 에 시트 '{SHEET}' 가 없습니다. 이름을 바꿨다면 되돌려 주세요")
        header = [c.value for c in wb[SHEET][1]]
        while header and header[-1] is None:
            header.pop()
        if [canon(h) for h in header] != COLUMNS:      # 옛 칸 이름(2026-12-02 전)도 읽는다. 쓸 때 새 이름이 된다
            raise LedgerError(f"{FILE} 의 머리글이 달라졌습니다. 머리글은 고치지 말고 되돌려 주세요")
        rows: list[Row] = []
        for no, r in enumerate(wb[SHEET].iter_rows(min_row=2, values_only=True), start=2):
            if all(v is None for v in r):
                continue
            v = list(r) + [None] * (len(COLUMNS) - len(r))
            try:
                rows.append(Row(_text(v[0]), _text(v[1]), _date(v[2]), int(v[3]), _text(v[4]), _text(v[5]), _text(v[6]), _qty(v[7]),
                                _qty(v[8]), _qty(v[9]), _text(v[10]), _text(v[11]), _text(v[12]), _text(v[13]), _text(v[14])))
            except (TypeError, ValueError, ArithmeticError):
                raise LedgerError(f"{FILE} 의 {no}번째 줄에 프로그램이 읽을 수 없는 값이 있습니다(줄 번호 · 수량 칸에 글자나 빈칸). "
                                  "엑셀에서 그 줄에 적은 것을 되돌린 뒤 다시 하세요. 모르겠으면 대표에게 알려 주세요") from None
        return rows
    finally:
        wb.close()


def read_ledger(data: Path) -> list[Row]:
    path = ledger_path(data)
    return _read(path) if path.exists() else []


def _places(value: Decimal) -> int:
    return max(0, -value.as_tuple().exponent)


def write_ledger(path: Path, rows: list[Row]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET
    for c, head in enumerate(COLUMNS, start=1):
        ws.cell(1, c).value = head
        ws.cell(1, c).font = Font(bold=True)
    for i, row in enumerate(rows, start=2):
        values = [row.po_no, row.customer, row.po_date, row.line, row.part, row.factory, row.spec, row.ordered, row.shipped, row.left,
                  row.tp, row.factory_order, row.keyin, row.last_ship, row.status]
        for c, value in enumerate(values, start=1):
            cell = ws.cell(i, c)
            if isinstance(value, Decimal):
                cell.value = Decimal(format(value, "f"))
                if _places(value):
                    cell.number_format = "0." + "0" * _places(value)
            elif isinstance(value, (date, datetime)):
                cell.value = value
                cell.number_format = "yyyy-mm-dd"
            else:
                cell.value = value if value != "" else None
                if c in TEXT_COLUMNS and value != "":
                    cell.number_format = "@"
    ws.freeze_panes = "A2"
    for col_no, column in enumerate(ws.iter_cols(), start=1):
        longest = max((len(str(c.value)) for c in column if c.value is not None), default=0)
        ws.column_dimensions[get_column_letter(col_no)].width = max(10, min(60, longest + 2))
    path = Path(path)
    temp = path.with_name(f"~{path.name}.tmp")
    try:
        wb.save(temp)
        os.replace(temp, path)
    finally:
        if temp.exists():
            temp.unlink()
