"""
파일 위치 (소스로 실행할 때와 exe 로 실행할 때 공통)
----------------------------------------------------
- 소스로 실행: 모든 파일이 이 .py 파일과 같은 폴더.
- exe(PyInstaller)로 실행: 프로그램 안에 묶인 기본 파일(부품 DB 엑셀, coordinates.py)을
  처음 실행할 때 exe 옆으로 복사해 둔다. 이후로는 exe 옆 파일을 읽고 저장하므로
  엑셀을 고치거나 좌표를 다시 찍으면 그대로 반영된다.
"""
import hashlib
import os
import shutil
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree

FROZEN = getattr(sys, "frozen", False)
APP_DIR = os.path.dirname(os.path.abspath(sys.executable if FROZEN else __file__))
BUNDLE_DIR = getattr(sys, "_MEIPASS", APP_DIR)

DB_REL = os.path.join("data", "harness_parts_db.xlsx")
LEGACY_REL = os.path.join("data", "harness_parts_db_legacy.xlsx")
USER_FILES = ("coordinates.py", DB_REL, LEGACY_REL)

# Exact hashes of the two previously distributed workbooks with Excel repair warnings.
# Never replace a user-edited v2 workbook just because its sheet names match.
REPAIR_DB_SHA256 = frozenset({
    # Exact unedited previous distribution; preserve a backup on upgrade.
    "66d40f55b647d783e4184c1f9a0ca1c0a8739e941f62ebef9ce6407acc8de78c",
    # Exact unedited pass3 distribution; preserve a backup on upgrade.
    "f4dede874fef302cb79e61955e3c7a5f5e24d61f4854180283f5a8dc52ab2366",
    # Exact unedited v4 distribution; retain backup.
    "4b7968f5f9755e6f86932676edf5b886af4ae882de0a6b60ba57191d3e4a81b5",
    # Exact unedited v3 distribution only; edited user files are preserved.
    "e5a8256ba482e4625c6eadaab7f2af22373aa453e4ffbfb2f7a70151cf2c6f84",
    # Exact unedited clean-v2 distribution; user-modified copies are never replaced.
    "40f06f837ab145da86a753bcbb12bd85168fbee3620d3b0e45ef675c163cdad9",
    "00a55aff5394e8a6f467c6644094f3f2c0079f695a391a4d17adda165514085b",
    "5a75a312bb369c2527d8f43360916eedb22d71073525bb70309dbb5f2c33cb06",
})


def user_file(rel: str) -> str:
    """사용자가 고칠 수 있는 파일 위치 (exe 옆 / 소스 폴더)."""
    return os.path.join(APP_DIR, rel)


def find_file(rel: str) -> str:
    """사용자 파일이 있으면 그것, 없으면 프로그램에 묶인 기본 파일."""
    p = user_file(rel)
    return p if os.path.exists(p) else os.path.join(BUNDLE_DIR, rel)


def _workbook_schema(path):
    """Read only workbook sheet names, never execute any spreadsheet content."""
    try:
        with ZipFile(path) as z:
            xml = ElementTree.fromstring(z.read("xl/workbook.xml"))
        names = {element.get("name") for element in xml.iter()
                 if element.tag.rsplit("}", 1)[-1] == "sheet"}
    except (OSError, ValueError, KeyError, ElementTree.ParseError):
        return "unknown"
    except Exception:
        return "unknown"
    if "02_품목마스터" in names and "09_호환관계" in names:
        return "etch_v2"
    if names & {"Inserts", "Connectors", "Contacts", "Hoods_Housings"}:
        return "legacy"
    return "unknown"


def _migrate_legacy_db(source, destination):
    """Upgrade legacy or an exact shipped broken v2; preserve old bytes in a unique backup."""
    source, destination = Path(source), Path(destination)
    if _workbook_schema(source) != "etch_v2" or not destination.is_file():
        return None
    if hashlib.sha256(source.read_bytes()).digest() == hashlib.sha256(destination.read_bytes()).digest():
        return None
    old_schema = _workbook_schema(destination)
    backup_stem = "harness_parts_db_before_v2"
    if old_schema == "etch_v2":
        with ZipFile(source) as z:
            if any(n.startswith(("xl/tables/", "xl/drawings/")) for n in z.namelist()):
                return None
        if hashlib.sha256(destination.read_bytes()).hexdigest() not in REPAIR_DB_SHA256:
            return None
        backup_stem = "harness_parts_db_before_repair"
    elif old_schema != "legacy":
        return None
    # A custom environment path is handled separately by PartsDb.
    i = 0
    while True:
        suffix = "" if i == 0 else f"_{i}"
        backup = destination.with_name(backup_stem + suffix + ".xlsx")
        try:
            with backup.open("xb") as out, destination.open("rb") as old:
                shutil.copyfileobj(old, out)
            break
        except FileExistsError:
            i += 1
    temporary = None
    try:
        fd, temporary = tempfile.mkstemp(suffix=".xlsx", dir=destination.parent)
        os.close(fd)
        shutil.copy2(source, temporary)
        os.replace(temporary, destination)
        return str(backup)
    finally:
        if temporary and os.path.exists(temporary):
            os.unlink(temporary)


def ensure_user_files() -> list[str]:
    """exe 로 처음 실행할 때 기본 파일을 exe 옆으로 복사. 복사한 파일 목록을 돌려준다."""
    if not FROZEN:
        return []
    copied = []
    for rel in USER_FILES:
        dst, src = user_file(rel), os.path.join(BUNDLE_DIR, rel)
        if os.path.exists(dst) or not os.path.exists(src):
            continue
        try:
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(src, dst)
            copied.append(dst)
        except OSError:
            pass                      # 쓰기 금지 폴더면 묶인 기본 파일을 그대로 사용
    if not os.environ.get("HARNESS_PARTS_DB"):
        try:
            backup = _migrate_legacy_db(os.path.join(BUNDLE_DIR, DB_REL), user_file(DB_REL))
            if backup:
                copied.append(backup)
                copied.append(user_file(DB_REL))
        except OSError:
            # Locked/read-only file: keep it, do not destroy user DB.
            pass
    return copied


# ---------------------------------------------------------------------
# 간단한 설정 저장 (마지막으로 고른 도면 종류 등) — exe 옆 / 소스 폴더의 settings.json
# ---------------------------------------------------------------------
def load_settings() -> dict:
    import json
    try:
        with open(user_file("settings.json"), encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(**values) -> None:
    import json
    data = load_settings()
    data.update(values)
    try:
        with open(user_file("settings.json"), "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except OSError:
        pass
