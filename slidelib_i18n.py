"""화면 언어 (한국어 / English).

코드의 문구는 한국어로 적고 tr() 로 감싼다. 영어 화면이면 tr() 이 slidelib_i18n_en.EN 에서 같은 한국어 문구의 영어를 찾아 돌려준다
(없으면 한국어 그대로). 대장에 저장하는 값(상태·판별 근거·작업 이름·역할 등)은 언제나 한국어 그대로 두고, 화면에 보일 때만 tr() 로 바꾼다.

언어는 프로그램을 켤 때 한 번 정한다: 환경 변수 SLIDELIB_LANG → 설정 파일 옆의 slidelib_ui.json → Windows 의 표시 언어.
"""
import json
import os
import sys
from pathlib import Path

LANGUAGES = ("auto", "ko", "en")


def ui_file():
    """언어 설정을 적는 파일. 설정 파일(slidelib_config.json)과 같은 폴더에 둔다 — 첫 실행 마법사도 이 언어로 떠야 해서 라이브러리 안에 두지 않는다."""
    if os.environ.get("SLIDELIB_CONFIG"):
        return Path(os.environ["SLIDELIB_CONFIG"]).with_name("slidelib_ui.json")
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent / "slidelib_ui.json"
    root = Path(__file__).resolve().parent
    if not (root / "slidelib_config.json").exists() and (root.parent / "slidelib_config.json").exists():
        return root.parent / "slidelib_ui.json"   # 코드로 실행할 때 설정이 한 단계 위에 있으면 그 옆 (slidelib_db.config_path 와 같은 규칙)
    return root / "slidelib_ui.json"


def system_language():
    """Windows 의 표시 언어가 한국어면 ko, 아니면 en."""
    try:
        import ctypes
        return "ko" if ctypes.windll.kernel32.GetUserDefaultUILanguage() & 0x3FF == 0x12 else "en"
    except Exception:
        return "ko"


def saved_choice():
    """사용자가 고른 것: auto / ko / en."""
    try:
        choice = json.loads(ui_file().read_text(encoding="utf-8")).get("language")
    except (OSError, ValueError, AttributeError):
        choice = None
    return choice if choice in LANGUAGES else "auto"


def save_choice(choice):
    """고른 언어를 적어 둔다. 다음에 켤 때부터 쓴다."""
    ui_file().write_text(json.dumps({"language": choice}, indent=1), encoding="utf-8")


def resolve():
    choice = os.environ.get("SLIDELIB_LANG") or saved_choice()
    return choice if choice in ("ko", "en") else system_language()


LANG = resolve()
EN = {}
if LANG == "en":
    from slidelib_i18n_en import EN  # noqa: E402


def tr(text):
    """화면에 보일 문구를 지금 언어로 돌려준다. 영어가 없는 문구는 한국어 그대로 나온다."""
    if LANG == "ko":
        return text
    return EN.get(text, text)
