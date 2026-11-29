"""시험 도구: 가짜(ACME) 보관 폴더와 읽은 내용 파일을 만든다. 실제 자료는 하나도 쓰지 않는다."""
import io
import json
from contextlib import redirect_stdout
from datetime import datetime
from pathlib import Path

from archive.__main__ import main
from archive.store import fingerprint, read_path

NOW = datetime(2026, 11, 29, 10, 0, 0)


def run(data: Path, *args: str, now: datetime = NOW) -> str:
    out = io.StringIO()
    with redirect_stdout(out):
        main(["--data", str(data), *args], now=now)
    return out.getvalue()


def code(data: Path, *args: str) -> int:
    with redirect_stdout(io.StringIO()):
        return main(["--data", str(data), *args], now=NOW)


def put(root: Path, data: Path, rel: str, docs: "list[dict] | None" = None, state: str = "읽음", why: str = "") -> Path:
    """보관 폴더에 가짜 파일 하나를 두고, 읽은 내용 파일도 쓴다(docs 가 None 이면 읽은 내용 파일은 쓰지 않는다)."""
    path = root / rel
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(b"%PDF fake " + rel.encode("utf-8"))
    if docs is not None:
        target = read_path(data, fingerprint(path))
        target.parent.mkdir(parents=True, exist_ok=True)
        body = {"지문": fingerprint(path), "파일": rel, "읽기상태": state, "읽지못한이유": why, "서류": docs}
        target.write_text(json.dumps(body, ensure_ascii=False, indent=1), encoding="utf-8")
    return path


def po_doc(no="PO-1001", day="2026-03-01", items=(("0120A001", "Coolant unit", "10", "9,700.00"), ("0120A002", "Manifold", "4", "1,850.00")),
           customer="ACME Cooling Co."):
    return {"종류": "고객PO", "숫자표기": "1,234.56", "PO번호": no, "발주일": day, "고객명": customer,
            "품목": [{"줄": str(i), "고객품목코드": part, "품명": name, "수량": qty, "단가": price}
                     for i, (part, name, qty, price) in enumerate(items, start=1)]}


def factory_doc(kind="공장CI", number="DN-0001", order="140000000001", day="2026-03-20", ordered="2026-03-05",
                items=(("ACMEA-00000001", "\\ACMEA/X/1/", "10", "7.100,00"), ("ACMEB-00000002", "", "4", "1.300,50"))):
    return {"종류": kind, "숫자표기": "1.234,56", "공장번호": number, "공장주문번호": order, "공장주문일": ordered, "날짜": day,
            "품목": [{"공장품목코드": code, "사양코드": spec, "수량": qty, "단가": price if kind == "공장CI" else ""}
                     for code, spec, qty, price in items]}


def cidn_doc(kind="고객CI", no="PO-1001", day="2026-03-21", items=(("0120A001", "10"), ("0120A002", "4")), number=""):
    return {"종류": kind, "숫자표기": "1,234.56", "PO번호": no, "날짜": day, "서류번호": number,
            "품목": [{"고객품목코드": part, "수량": qty} for part, qty in items]}


def complete_order(root: Path, data: Path, customer="ACME", no="PO-1001") -> None:
    """출하가 끝난 주문 하나: 고객 PO · 공장 CI · 공장 DN · 고객 CI."""
    put(root, data, f"{customer}/{no}/PO_{no}.pdf", [po_doc(no)])
    put(root, data, f"{customer}/{no}/factory_ci.pdf", [factory_doc("공장CI")])
    put(root, data, f"{customer}/{no}/factory_dn.pdf", [factory_doc("공장DN")])
    put(root, data, f"{customer}/{no}/CIDN_{no}.pdf", [cidn_doc("고객CI", no), cidn_doc("고객DN", no)])
