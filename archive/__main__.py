"""보관 서류 읽기 — 명령.

  scan <보관 폴더>        고객 폴더와 파일 목록을 만든다(아무것도 넣지 않는다)
  status                  고객마다 어디까지 했는지
  next ["<고객>"]         다음에 읽을 파일들(읽을 파일 · 읽은 내용을 쓸 곳)
  show "<파일>"           엑셀 서류의 칸 글자를 그대로 보여 준다
  check "<읽은 내용 파일>"…  읽은 내용 파일의 모양 검사
  apply "<고객>" | --all  짝을 맞춰 PO누적 · 공장코드에 넣는다
  left ["<고객>"]         못 넣은 것과 까닭
  partial                 일부만 선적한 PO
"""
import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

from archive import docs
from archive.codes import CodeError
from archive.keys import NumberError
from archive.ledger import LedgerError
from archive.store import LIST_FILE, StoreError, archive_root, customers, listed, read_csv, read_path, scan, work_dir
from archive.work import DIFFERENT, DONE_FILE, LEFT_FILE, apply_customer, customer_files, partial_lines

DEFAULT_DATA = r"C:\PO작업실"
BATCH = 15


def _show(path: Path) -> list[str]:
    kind = path.suffix.casefold()
    if kind not in (".xlsx", ".xlsm"):
        return [f"{path.name}: 이 프로그램이 칸을 보여 줄 수 있는 것은 .xlsx · .xlsm 입니다. PDF · 그림은 직접 열어 읽고, 열 수 없는 파일은 "
                "읽은 내용 파일에 「읽지 못함」과 까닭을 적으세요"]
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    lines: list[str] = []
    try:
        for ws in wb.worksheets:
            lines.append(f"== 시트 {ws.title}")
            for row in ws.iter_rows():
                cells = [f"{c.coordinate}={c.value}" for c in row if c.value not in (None, "")]
                if cells:
                    lines.append("  " + " | ".join(cells))
                if len(lines) > 600:
                    return lines + ["(너무 길어 여기까지만 보여 줍니다)"]
    finally:
        wb.close()
    return lines


class Wrong(Exception):
    """검사에서 고쳐야 할 곳이 나왔다. 출력은 그대로 보이고 끝난 값만 1."""


def _applied(data: Path, name: str, total: int) -> str:
    row = next((r for r in read_csv(work_dir(data) / DONE_FILE) if r.get("고객") == name), None)
    if row is None:
        return "아직 넣지 않음"
    more = "" if str(row.get("파일 수")) == str(total) else " (그 뒤 파일 수가 달라졌습니다 — 다시 넣으세요)"
    return f"넣음 {row['일시']}{more}"


def _run(args, now: datetime) -> list[str]:
    data = Path(args.data)
    if args.command == "scan":
        rows = scan(data, Path(args.root))
        names = customers(data)
        out = [f"보관 폴더: {args.root}", f"고객 폴더 {len(names)}개 · 파일 {len(rows)}개 (목록: {work_dir(data) / LIST_FILE})"]
        for name in names:
            mine = [r for r in rows if r["고객"] == name]
            kinds: dict[str, int] = {}
            for r in mine:
                kinds[r["종류"]] = kinds.get(r["종류"], 0) + 1
            out.append(f"  {name}: 파일 {len(mine)}개" + (" (" + ", ".join(f"{k} {n}" for k, n in sorted(kinds.items())) + ")" if kinds else ""))
        return out + ["아무것도 넣지 않았습니다. 이제 읽기를 시작할 수 있습니다(next)"]
    if args.command == "status":
        out = []
        for name in customers(data):
            ready, unread, bad, unreadable = customer_files(data, name)
            total = len(listed(data, name))
            skipped = total - len(ready) - len(unread) - len(bad) - len(unreadable)
            out.append(f"{name}: 파일 {total}개 · 읽음 {len(ready)} · 아직 {len(unread)} · 고쳐야 함 {len(bad)} · 읽지 못함 {len(unreadable)} · "
                       f"해당 없음 {skipped} · {_applied(data, name, total)}")
        left = read_csv(work_dir(data) / LEFT_FILE)
        return out + [f"못 넣은 것 {sum(1 for r in left if r['무엇'] != DIFFERENT)}건 · 표와 다름 {sum(1 for r in left if r['무엇'] == DIFFERENT)}건(left 로 봅니다)"]
    if args.command == "next":
        root = archive_root(data)
        names = [args.customer] if args.customer else customers(data)
        for name in names:
            unread = customer_files(data, name)[1]
            if unread:
                todo = [{"고객": name, "파일": r["경로"], "읽을파일": str(root / r["경로"]), "지문": r["지문"],
                         "쓸파일": str(read_path(data, r["지문"]))} for r in unread[:BATCH]]
                return [json.dumps(todo, ensure_ascii=False, indent=1),
                        f"읽을 파일 {len(todo)}개(고객 {name} · 이 고객에 남은 파일 {len(unread)}개). 다 읽으면 check 로 검사한 뒤 next 를 다시 하세요"]
        waiting = [name for name in names if listed(data, name) and not _applied(data, name, len(listed(data, name))).startswith("넣음")]
        if waiting:
            return ["[]", f"읽을 파일 0개 — 모두 읽었습니다. 아직 넣지 않은 고객: {', '.join(waiting)} (apply \"<고객>\")"]
        return ["[]", "읽을 파일 0개 — 모두 읽고 모두 넣었습니다"]
    if args.command == "show":
        return _show(Path(args.path))
    if args.command == "check":
        out, wrong = [], 0
        for text in args.paths:
            _, errors = docs.load(Path(text))
            if errors:
                wrong += 1
                out.append(f"{Path(text).name}: 고쳐야 할 곳 {len(errors)}개")
                out.extend(f"  - {e}" for e in errors)
        if wrong:
            raise Wrong(out + [f"고쳐야 할 파일 {wrong}개"])
        return out + [f"모두 정상({len(args.paths)}개)"]
    if args.command == "apply":
        names = customers(data) if args.all else [args.customer]
        if not args.all and not args.customer:
            return ["고객 이름을 적거나 --all 을 붙이세요"]
        out: list[str] = []
        for name in names:
            if not listed(data, name):
                out.append(f"{name}: 파일이 없습니다")
                continue
            out.extend(apply_customer(data, name, now))
        return out
    if args.command == "left":
        rows = [r for r in read_csv(work_dir(data) / LEFT_FILE) if not args.customer or r["고객"] == args.customer]
        left, differ = [r for r in rows if r["무엇"] != DIFFERENT], [r for r in rows if r["무엇"] == DIFFERENT]
        out = [f"못 넣은 것 {len(left)}건"] + [f"  [{r['고객']}] {r['무엇']} — {r['까닭']}" for r in left]
        if differ:
            out.append(f"표와 다름 {len(differ)}건(넣은 것입니다 — 공장코드 파일은 그대로, PO누적의 그 PO 줄에는 서류의 코드):")
            out.extend(f"  [{r['고객']}] {r['까닭']}" for r in differ)
        return out
    if args.command == "partial":
        return partial_lines(data)
    return [__doc__]


def main(argv: "list[str] | None" = None, now: "datetime | None" = None) -> int:
    parser = argparse.ArgumentParser(prog="archive", description="보관 서류 읽기")
    parser.add_argument("--data", default=DEFAULT_DATA, help="자료 폴더(공장코드.xlsx 가 있는 곳)")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("scan").add_argument("root")
    sub.add_parser("status")
    sub.add_parser("next").add_argument("customer", nargs="?")
    sub.add_parser("show").add_argument("path")
    sub.add_parser("check").add_argument("paths", nargs="+")
    one = sub.add_parser("apply")
    one.add_argument("customer", nargs="?")
    one.add_argument("--all", action="store_true")
    sub.add_parser("left").add_argument("customer", nargs="?")
    sub.add_parser("partial")
    args = parser.parse_args(argv)
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    try:
        lines = _run(args, now or datetime.now())
    except Wrong as e:
        print("\n".join(e.args[0]))
        return 1
    except (StoreError, LedgerError, CodeError, NumberError) as e:
        print(f"멈춤: {e}")
        return 1
    print("\n".join(lines))
    return 0


if __name__ == "__main__":
    sys.exit(main())
