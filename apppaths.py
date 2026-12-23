"""
파일 위치 (소스로 실행할 때와 exe 로 실행할 때 공통)
----------------------------------------------------
- 소스로 실행: 모든 파일이 이 .py 파일과 같은 폴더.
- exe(PyInstaller)로 실행: 프로그램 안에 묶인 기본 파일(부품 DB 엑셀, coordinates.py)을
  처음 실행할 때 exe 옆으로 복사해 둔다. 이후로는 exe 옆 파일을 읽고 저장하므로
  엑셀을 고치거나 좌표를 다시 찍으면 그대로 반영된다.
"""
import os
import shutil
import sys

FROZEN = getattr(sys, "frozen", False)
APP_DIR = os.path.dirname(os.path.abspath(sys.executable if FROZEN else __file__))
BUNDLE_DIR = getattr(sys, "_MEIPASS", APP_DIR)

USER_FILES = ("coordinates.py", os.path.join("data", "harness_parts_db.xlsx"))


def user_file(rel: str) -> str:
    """사용자가 고칠 수 있는 파일 위치 (exe 옆 / 소스 폴더)."""
    return os.path.join(APP_DIR, rel)


def find_file(rel: str) -> str:
    """사용자 파일이 있으면 그것, 없으면 프로그램에 묶인 기본 파일."""
    p = user_file(rel)
    return p if os.path.exists(p) else os.path.join(BUNDLE_DIR, rel)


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
