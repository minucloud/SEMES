"""파일 위치. 기준 좌표만 내장하며 새 부품 DB는 빈 상태로 생성합니다.
사용자 폴더의 기존 coordinates.py 및 기존 DB 파일은 삭제하거나 덮어쓰지 않습니다.
"""
import os
import shutil
import sys

FROZEN = getattr(sys, 'frozen', False)
APP_DIR = os.path.dirname(os.path.abspath(sys.executable if FROZEN else __file__))
BUNDLE_DIR = getattr(sys, '_MEIPASS', APP_DIR)
USER_FILES = ('coordinates.py',)


def user_file(rel: str) -> str:
    return os.path.join(APP_DIR, rel)


def find_file(rel: str) -> str:
    path = user_file(rel)
    return path if os.path.exists(path) else os.path.join(BUNDLE_DIR, rel)


def ensure_user_files() -> list[str]:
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
            pass
    return copied


def load_settings() -> dict:
    import json
    try:
        with open(user_file('settings.json'), encoding='utf-8') as file:
            data = json.load(file)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(**values) -> None:
    import json
    data = load_settings()
    data.update(values)
    try:
        with open(user_file('settings.json'), 'w', encoding='utf-8') as file:
            json.dump(data, file, ensure_ascii=False, indent=2)
    except OSError:
        pass
