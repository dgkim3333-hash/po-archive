"""작업 폴더(자료 폴더의 `보관서류`)와 보관 폴더 훑기. 보관 폴더의 파일은 읽기만 한다."""
import csv
import hashlib
import json
import os
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path

WORK = "보관서류"
LIST_FILE = "목록.csv"
LIST_COLUMNS = ["고객", "경로", "종류", "크기", "지문"]
SKIP_NAMES = {"thumbs.db", "desktop.ini", ".ds_store"}
TOP = "(맨 위)"


class StoreError(Exception):
    """메시지는 사용자에게 그대로 보인다."""


def work_dir(data: Path) -> Path:
    return Path(data) / WORK


def read_path(data: Path, print_: str) -> Path:
    """그 파일을 읽은 내용을 적는 곳."""
    return work_dir(data) / "읽음" / f"{print_}.json"


def fingerprint(path: Path) -> str:
    """파일 내용으로 만든 지문(이름을 바꾸거나 옮겨도 같다)."""
    digest = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()[:16]


def read_csv(path: Path) -> list[dict]:
    if not Path(path).exists():
        return []
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def write_csv(path: Path, columns: list[str], rows: list[dict]) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_name(f"~{path.name}.tmp")
    try:
        with open(temp, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
            writer.writeheader()
            writer.writerows(rows)
        os.replace(temp, path)
    except PermissionError:
        temp.unlink(missing_ok=True)
        raise StoreError(f"{path.name} 에 쓸 수 없습니다(엑셀에 열려 있으면 닫고 다시 하세요)") from None


def settings(data: Path) -> dict:
    path = work_dir(data) / "설정.json"
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}


def archive_root(data: Path) -> Path:
    root = settings(data).get("보관폴더", "")
    if not root:
        raise StoreError("아직 조사하지 않았습니다. 먼저 보관 폴더를 조사하세요(scan <보관 폴더>)")
    return Path(root)


def scan(data: Path, root: Path) -> list[dict]:
    """보관 폴더를 훑어 목록.csv 를 만든다. 보관 폴더에는 아무것도 쓰지 않는다."""
    root = Path(root)
    if not root.is_dir():
        raise StoreError(f"보관 폴더 '{root}' 를 찾을 수 없습니다")
    here, home = root.resolve(), Path(data).resolve()
    if here == home or home in here.parents or here in home.parents:
        raise StoreError(f"'{root}' 는 자료 폴더({data})이거나 그 안 · 그것을 감싸는 폴더입니다. 고객 이름 폴더들이 들어 있는, 서류가 보관된 "
                         "폴더를 알려 주세요")
    rows: list[dict] = []
    for path in sorted(root.rglob("*")):
        if not path.is_file() or path.name.startswith("~$") or path.name.casefold() in SKIP_NAMES:
            continue
        rel = path.relative_to(root)
        customer = rel.parts[0] if len(rel.parts) > 1 else TOP
        rows.append({"고객": customer, "경로": rel.as_posix(), "종류": path.suffix.casefold().lstrip(".") or "(없음)",
                     "크기": path.stat().st_size, "지문": fingerprint(path)})
    (work_dir(data) / "읽음").mkdir(parents=True, exist_ok=True)
    (work_dir(data) / "설정.json").write_text(json.dumps({"보관폴더": str(root)}, ensure_ascii=False), encoding="utf-8")
    write_csv(work_dir(data) / LIST_FILE, LIST_COLUMNS, rows)
    return rows


def customers(data: Path) -> list[str]:
    """고객 폴더 이름들(파일이 없는 폴더 포함)."""
    root = archive_root(data)
    names = [p.name for p in sorted(root.iterdir()) if p.is_dir()] if root.is_dir() else []
    listed = list(dict.fromkeys(row["고객"] for row in read_csv(work_dir(data) / LIST_FILE)))
    return list(dict.fromkeys(names + listed))


def listed(data: Path, customer: "str | None" = None) -> list[dict]:
    rows = read_csv(work_dir(data) / LIST_FILE)
    return [row for row in rows if customer is None or row["고객"] == customer]


def backup_copy(path: Path, folder: Path, now: datetime) -> Path:
    path, folder = Path(path), Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    base = f"{path.stem}_{now:%Y%m%d_%H%M%S}"
    target = folder / f"{base}{path.suffix}"
    n = 2
    while target.exists():
        target = folder / f"{base}_{n}{path.suffix}"
        n += 1
    shutil.copy2(path, target)
    return target


def _held_by_other(path: Path) -> bool:
    if sys.platform == "win32":
        import ctypes
        from ctypes import wintypes
        create = ctypes.windll.kernel32.CreateFileW
        create.restype = wintypes.HANDLE
        create.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID, wintypes.DWORD, wintypes.DWORD,
                           wintypes.HANDLE]
        handle = create(str(path), 0xC0000000, 0, None, 3, 0, None)
        if handle == wintypes.HANDLE(-1).value:
            return True
        ctypes.windll.kernel32.CloseHandle(handle)
        return False
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True


def is_locked(path: Path) -> bool:
    """다른 프로그램(엑셀 등)이 파일을 열고 있으면 True. 없는 파일은 False."""
    path = Path(path)
    if not path.exists():
        return False
    for wait in (0.1, 0.2, 0.3):
        if not _held_by_other(path):
            return False
        time.sleep(wait)
    return _held_by_other(path)
