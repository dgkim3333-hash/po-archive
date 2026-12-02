"""공장코드.xlsx: 품목코드 → 공장코드 · 사양 코드. 없는 품목만 새 줄로 넣고, 있는 값은 바꾸지 않는다.

표의 칸은 영어 이름이다(Item · Item Code · Factory Item · Factory Code · Spec Code). 옛 칸 이름으로 만든 표도 읽고,
쓸 때 지금 모양으로 맞춘다(PO 작업실의 factory_codes._upgrade 와 같은 일).
"""
import io
import os
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from archive.keys import item_code, spec_key, squash
from archive.names import FACTORY_CODE, FACTORY_ITEM, ITEM, ITEM_CODE, SPEC_CODE, canon, factory_item
from archive.store import backup_copy

CODE_FILE = "공장코드.xlsx"
CUSTOMER, FACTORY, SPEC, NAME, SOURCE, DAY, NOTE, MEMO = ITEM_CODE, FACTORY_CODE, SPEC_CODE, "품명", "출처", "넣은 날", "확인", "메모"
CODE_COLUMNS = [ITEM, CUSTOMER, FACTORY_ITEM, FACTORY, SPEC, NAME, SOURCE, DAY, NOTE, MEMO]
WIDTHS = {ITEM: 16, CUSTOMER: 18, FACTORY_ITEM: 16, FACTORY: 26, SPEC: 26, NAME: 20, SOURCE: 28, DAY: 12, NOTE: 34, MEMO: 20}


class CodeError(Exception):
    """메시지는 사용자에게 그대로 보인다."""


def _text(value) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def load_codes(path: Path) -> dict[str, tuple[str, str, str]]:
    """열쇠 item_code(품목코드) → (품목코드, 공장코드, 사양 코드). 파일이 없으면 빈 표. 옛 칸 이름의 표도 읽는다."""
    path = Path(path)
    if not path.exists():
        return {}
    try:
        wb = openpyxl.load_workbook(io.BytesIO(path.read_bytes()), data_only=True)
    except Exception as e:
        raise CodeError(f"{CODE_FILE} 를 열지 못했습니다(엑셀에 열려 있으면 닫으세요): {e}") from None
    try:
        rows = list(wb.worksheets[0].iter_rows(values_only=True))
    finally:
        wb.close()
    header = [canon(_text(v)) for v in (rows[0] if rows else [])]
    if CUSTOMER not in header or FACTORY not in header:
        raise CodeError(f"{CODE_FILE} 첫 줄(머리글)에 '{CUSTOMER}' 와 '{FACTORY}' 열이 있어야 합니다")
    at = {name: header.index(name) for name in (CUSTOMER, FACTORY, SPEC) if name in header}

    def cell(row, name):
        i = at.get(name)
        return _text(row[i]) if i is not None and i < len(row) else ""
    table: dict[str, tuple[str, str, str]] = {}
    for row in rows[1:]:
        customer, factory = cell(row, CUSTOMER), cell(row, FACTORY)
        if not customer or not factory:
            continue
        key = item_code(customer)
        old = table.get(key)
        if old is None:
            table[key] = (customer, factory, cell(row, SPEC))
        elif squash(old[1]) != squash(factory):
            raise CodeError(f"{CODE_FILE} 에 같은 품목이 다른 공장 코드로 두 줄 있습니다({old[0]} → {old[1]} / {customer} → {factory}). "
                            "표를 먼저 고친 뒤 다시 하세요(아무것도 넣지 않았습니다)")
        elif cell(row, SPEC) and not old[2]:
            table[key] = (old[0], old[1], cell(row, SPEC))
    return table


def _upgrade(ws) -> dict[str, int]:
    """시트를 지금 모양으로 맞추고 칸 이름 → 칸 번호를 돌려준다(쓰기 직전에만 부른다).

    옛 칸 이름을 새 이름으로 바꾸고, 없으면 Item 칸(Item Code 바로 앞) · Factory Item 칸(Factory Code 바로 앞)을 끼워 넣고,
    Spec Code · 품명 · 출처 · 넣은 날 · 확인 칸을 끝에 더한다. Factory Item 은 Factory Code 로 다시 채운다(계산되는 칸).
    """
    def header() -> list[str]:
        return [canon(_text(c.value)) for c in ws[1]]

    for cell in ws[1]:
        if cell.value is not None and canon(_text(cell.value)) != str(cell.value):
            cell.value = canon(_text(cell.value))
    for new, before in ((ITEM, CUSTOMER), (FACTORY_ITEM, FACTORY)):
        if new in header():
            continue
        at = header().index(before) + 1
        widths = {n: ws.column_dimensions[get_column_letter(n)].width for n in range(at, ws.max_column + 1)}
        ws.insert_cols(at)
        for n, width in widths.items():                # 끼워 넣은 칸 뒤의 너비를 한 칸씩 민다
            ws.column_dimensions[get_column_letter(n + 1)].width = width
        ws.column_dimensions[get_column_letter(at)].width = WIDTHS[new]
        ws.cell(1, at, new).font = Font(bold=True)
    names_now = header()
    for column in (SPEC, NAME, SOURCE, DAY, NOTE):
        if column not in names_now:
            names_now.append(column)
            ws.cell(1, len(names_now), column).font = Font(bold=True)
    at = {column: names_now.index(column) + 1 for column in names_now if column}
    for r in range(2, ws.max_row + 1):
        code = _text(ws.cell(r, at[FACTORY]).value)
        if code or ws.cell(r, at[FACTORY_ITEM]).value not in (None, ""):
            ws.cell(r, at[FACTORY_ITEM], factory_item(code) or None).number_format = "@"
    return at


def add_codes(path: Path, entries: list[tuple[str, str, str, str, str, str]], now: datetime, backup_dir: Path) -> dict[str, list[str]]:
    """entries: (품목코드, 공장코드, 사양 코드, 품명, 출처, 확인 글). 돌려주는 것: added · filled · same · different.

    없는 품목은 새 줄. 공장 코드가 같고 표의 사양 칸만 비었으면 그 칸을 채운다. 공장 코드가 다르면 바꾸지 않는다(different).
    """
    path = Path(path)
    table = load_codes(path)
    report: dict[str, list[str]] = {"added": [], "filled": [], "same": [], "different": []}
    fresh: list[tuple] = []
    fills: dict[str, tuple[str, str]] = {}
    for customer, factory, spec, name, source, note in entries:
        key = item_code(customer)
        old = table.get(key)
        if old is None:
            fresh.append((customer, factory, spec, name, source, note))
            table[key] = (customer, factory, spec)
        elif squash(old[1]) != squash(factory):
            report["different"].append(f"{customer}: 표 {old[1]} · 서류 {factory}({source})")
        elif spec and not spec_key(old[2]):
            fills[key] = (customer, spec)
            table[key] = (old[0], old[1], spec)
        else:
            report["same"].append(customer)
    if not fresh and not fills:
        return report
    if path.exists():
        wb = openpyxl.load_workbook(path)
        ws = wb.worksheets[0]
        backup_copy(path, backup_dir, now)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "공장코드"
        for c, head in enumerate(CODE_COLUMNS, start=1):
            ws.cell(1, c, head).font = Font(bold=True)
            ws.column_dimensions[get_column_letter(c)].width = WIDTHS[head]
        ws.freeze_panes = "A2"
    try:
        at = _upgrade(ws)
        last = max((r for r in range(1, ws.max_row + 1)
                    if any(ws.cell(r, col).value not in (None, "") for col in range(1, ws.max_column + 1))), default=1)
        blank = {}                                     # 품목코드만 있고 공장 코드가 빈 줄: 그 줄을 채운다(줄을 또 만들지 않는다)
        for r in range(2, last + 1):
            customer_cell = _text(ws.cell(r, at[CUSTOMER]).value)
            if customer_cell and not _text(ws.cell(r, at[FACTORY]).value):
                blank.setdefault(item_code(customer_cell), r)
        offset = 0
        for customer, factory, spec, name, source, note in fresh:
            row_no = blank.pop(item_code(customer), None)
            fill_only = row_no is not None
            if row_no is None:
                offset += 1
                row_no = last + offset
            for column, value in ((CUSTOMER, customer), (FACTORY_ITEM, factory_item(factory) or None), (FACTORY, factory), (SPEC, spec or None), (NAME, name or None), (SOURCE, source),
                                  (DAY, f"{now:%Y-%m-%d}"), (NOTE, note)):
                if fill_only and (column == CUSTOMER or _text(ws.cell(row_no, at[column]).value)):
                    continue                           # 있는 글은 그대로 둔다
                cell = ws.cell(row_no, at[column], value)
                if column in (CUSTOMER, FACTORY_ITEM, FACTORY, SPEC):
                    cell.number_format = "@"
            report["added"].append(customer)
        for r in range(2, last + 1):
            got = fills.get(item_code(_text(ws.cell(r, at[CUSTOMER]).value)))
            if got is not None and not spec_key(_text(ws.cell(r, at[SPEC]).value)) and _text(ws.cell(r, at[FACTORY]).value):
                ws.cell(r, at[SPEC], got[1]).number_format = "@"
                if got[0] not in report["filled"]:
                    report["filled"].append(got[0])
        temp = path.with_name(f"~{path.name}.tmp")
        try:
            wb.save(temp)
            os.replace(temp, path)
        finally:
            if temp.exists():
                temp.unlink()
    finally:
        wb.close()
    return report
