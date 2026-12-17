"""SlideLib 설정, 대장(SQLite), 사용처 스캔·엑셀 출력."""
import contextlib
import json
import os
import sqlite3
import sys
import time
import zipfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

if getattr(sys, "frozen", False):   # exe 하나로 묶었을 때: 설정 파일은 exe 옆에 둔다 (__file__ 은 실행할 때마다 지워지는 임시 폴더다)
    ROOT = Path(sys.executable).resolve().parent
else:
    ROOT = Path(__file__).resolve().parent   # 설정 파일은 코드 옆에 둔다
sys.path.insert(0, str(Path(__file__).resolve().parent))
from scan_folder import ONLINE_ONLY, slide_info  # noqa: E402
from slidelib_scan import scan_deck  # noqa: E402
import slidelib_i18n as i18n  # noqa: E402
from slidelib_i18n import tr  # noqa: E402

SCHEMA = """
CREATE TABLE IF NOT EXISTS slides (
    slide_id TEXT PRIMARY KEY, prefix TEXT, seq INTEGER, title TEXT, current_rev INTEGER,
    status TEXT DEFAULT '릴리즈', lib_id TEXT, file TEXT, thumb TEXT, created_at TEXT);
CREATE TABLE IF NOT EXISTS revisions (
    slide_id TEXT, rev INTEGER, h_full TEXT, h_text TEXT, first_seen TEXT,
    source_deck TEXT, source_index INTEGER, file TEXT, note TEXT, PRIMARY KEY (slide_id, rev));
CREATE TABLE IF NOT EXISTS decks (
    path TEXT PRIMARY KEY, slide_count INTEGER, size INTEGER, mtime REAL, updatable INTEGER, scanned_at TEXT);
CREATE TABLE IF NOT EXISTS usages (
    deck_path TEXT, slide_index INTEGER, slide_id TEXT, rev INTEGER, state TEXT, basis TEXT,
    title TEXT, h_full TEXT, h_text TEXT, PRIMARY KEY (deck_path, slide_index));
CREATE TABLE IF NOT EXISTS removed (slide_id TEXT PRIMARY KEY, prefix TEXT, seq INTEGER, title TEXT, removed_at TEXT);
CREATE TABLE IF NOT EXISTS ignored (h_text TEXT PRIMARY KEY, slide_id TEXT);
CREATE TABLE IF NOT EXISTS rev_alias (h_full TEXT, h_text TEXT, slide_id TEXT, rev INTEGER, PRIMARY KEY (h_full, slide_id, rev));
CREATE TABLE IF NOT EXISTS stale_tags (deck_path TEXT, slide_id TEXT, tag_rev INTEGER, tag_hash TEXT, h_full TEXT,
    PRIMARY KEY (deck_path, slide_id, tag_rev, tag_hash));
CREATE TABLE IF NOT EXISTS unread_usages (deck_path TEXT, slide_id TEXT, rev INTEGER, PRIMARY KEY (deck_path, slide_id, rev));
CREATE TABLE IF NOT EXISTS moves_done (token TEXT PRIMARY KEY, how TEXT);
CREATE TABLE IF NOT EXISTS lib_cache (slide_id TEXT PRIMARY KEY, mtime REAL, size INTEGER, h_full TEXT, h_text TEXT);
CREATE TABLE IF NOT EXISTS deck_cache (path TEXT PRIMARY KEY, mtime REAL, size INTEGER, data TEXT);
CREATE TABLE IF NOT EXISTS log (at TEXT, action TEXT, slide_id TEXT, deck_path TEXT, detail TEXT);
CREATE TABLE IF NOT EXISTS collections (name TEXT, slide_id TEXT, added_at TEXT, PRIMARY KEY (name, slide_id));
"""

FAVORITE = "★"   # collections 표에서 즐겨찾기를 뜻하는 모음 이름

# 화면·엑셀에 보이는 사용처 상태의 이름. 대장(usages.state)에는 원래 값을 그대로 적는다
STATE_LABEL = {"로컬수정": "덱에서 고침"}


def state_label(state):
    return tr(STATE_LABEL.get(state, state))   # 영어 화면이면 영어 이름으로


# ---------- 설정 ----------

# 처음 쓰는 사람의 분류 규칙. 새로 등록하는 슬라이드의 분류를 정한다. '공통'은 어디에도 맞지 않을 때 쓴다.
# dividers = 간지 제목(전체가 같을 때), words = 스캔 폴더 아래의 폴더·파일 이름에 든 낱말 (위의 규칙부터 먼저 본다)
# 슬라이드 ID 는 규칙과 상관없이 프로그램이 id_prefix 와 번호로 매긴다 (예: S-0001). 사용자가 정하는 것은 분류뿐이다
DEFAULT_CATEGORY_RULES = {"default": "공통",
                          "rules": [{"category": c, "dividers": [c], "words": [c]} for c in ("기획", "설계", "운영")]}
DEFAULT_TOC_TITLES = ["목차", "CONTENTS"]
if i18n.LANG == "en":   # 영어 화면으로 처음 쓰는 사람의 기본값 (이미 있는 설정은 바꾸지 않는다)
    DEFAULT_CATEGORY_RULES = {"default": "General",
                              "rules": [{"category": c, "dividers": [c], "words": [c]} for c in ("Strategy", "Product", "Operations")]}
    DEFAULT_TOC_TITLES = ["Contents", "Table of contents", "Agenda", "목차"]


def config_path():
    # SLIDELIB_CONFIG 로 다른 설정 파일을 지정할 수 있다 (시험용 임시 라이브러리)
    if os.environ.get("SLIDELIB_CONFIG"):
        return Path(os.environ["SLIDELIB_CONFIG"])
    here, above = ROOT / "slidelib_config.json", ROOT.parent / "slidelib_config.json"
    # 코드로 실행할 때: 코드 옆에 없고 한 단계 위(저장소 밖)에 있으면 그것을 쓴다 — 개인 설정을 저장소에 두지 않으려고
    if not getattr(sys, "frozen", False) and not here.exists() and above.exists():
        return above
    return here


def needs_setup():
    """처음 켰는가: 설정 파일이 없거나, 적힌 라이브러리 폴더가 없다. 그러면 첫 실행 마법사를 띄운다."""
    if not config_path().exists():
        return True
    try:
        return not Path(json.loads(config_path().read_text(encoding="utf-8"))["library_root"]).is_dir()
    except (ValueError, KeyError, TypeError):
        return True


def with_defaults(cfg):
    """설정에 빠진 항목을 기본값으로 채운다. 업무 규칙(분류, 등록하지 않는 장, 폴더 이름의 날짜)도 여기서 채운다."""
    cfg.setdefault("lib_id", "PERSONAL")
    cfg.setdefault("id_format", "{prefix}-{seq:04d}")
    cfg.setdefault("id_prefix", "S")   # 새 슬라이드 ID 의 앞부분. 프로그램이 정하고 사용자는 고르지 않는다
    cfg.setdefault("scan_folders", [])
    cfg.setdefault("update_folders", [])
    if "category_rules" not in cfg:   # 예전 설정의 ID 접두어 규칙(id_rules)은 그대로 분류 규칙으로 옮긴다
        old = cfg.pop("id_rules", None)
        cfg["category_rules"] = ({"default": old.get("default") or "공통",
                                  "rules": [{"category": p["prefix"], "dividers": p.get("dividers", []), "words": p.get("words", [])}
                                            for p in old.get("prefixes", [])]}
                                 if isinstance(old, dict) else json.loads(json.dumps(DEFAULT_CATEGORY_RULES)))
    cfg.setdefault("cover_chars", 80)               # 첫 장의 글자가 이보다 적으면 표지로 보고 등록하지 않는다
    cfg.setdefault("toc_titles", list(DEFAULT_TOC_TITLES))   # 제목이 이것이면 목차로 보고 등록하지 않는다 (띄어쓰기·대소문자 무시)
    cfg.setdefault("folder_date", True)             # 폴더 이름 앞의 YY_MMDD(예: 26_0921)를 덱의 날짜로 쓴다
    # 용량·보관 (slidelib.prune_storage): 라이브러리 폴더 전체가 한도를 넘으면 (1) 기한이 지난 보관분을 지우고 (2) 그래도 넘으면
    # 오래된 것부터 한도 아래로 지운다. 지우는 것은 덱 백업·제외 보관·이전 Rev 파일뿐이고 현재본·썸네일·대장은 두며, 지운 것은 덱을 다시 스캔하면 되살아난다
    cfg.setdefault("max_gb", 10)                    # 한도 (0 = 한도 없음)
    cfg.setdefault("keep_backup_days", 180)         # 덱 백업(_backup): 교체·태그 기록 직전의 덱 사본
    cfg.setdefault("keep_removed_days", 180)        # 제외한 슬라이드의 보관 파일(_removed): 지나면 완전히 지운다 (기록은 남아 번호 재사용·재등록을 막는다)
    cfg.pop("keep_history_days", None)              # (예전 설정) 이전 Rev 파일만 따로 지우지 않는다. 슬라이드는 ID 단위로 뺀다
    cfg.setdefault("prune_by_date", False)          # 용량에 여유가 있어도 기한이 지난 보관분을 지울지 (기본: 한도를 넘었을 때만)
    cfg.setdefault("keep_unused_days", 365)         # 라이브러리 보관: 마지막으로 쓰인 날(그 ID 의 어느 Rev 든 든 덱 중 가장 최근)부터 이 날이 지나면 제외 (0 = 안 함)
    cfg.setdefault("auto_drop_unused", False)       # 한도를 맞추려고 오래 안 쓴 슬라이드를 뺄 때 묻지 않고 바로 뺄지
    cfg.setdefault("skip_media", True)              # 동영상·오디오가 든 장은 등록하지 않는다 (등록 규칙)
    cfg.setdefault("max_slide_mb", 0)               # 한 장이 이 크기(MB)를 넘으면 등록하지 않는다. 0 = 끔
    cfg.setdefault("tidy_unused_revs", True)        # 어느 덱에도 없는 Rev 는 스캔할 때 제외 보관으로 옮긴다 (slidelib_sync.unused_revisions)
    cfg.setdefault("copies_as_new", True)           # 덱 안에서 복제해 고친 장은 원본의 개정·충돌이 아니라 새 슬라이드로 등록한다 (slidelib_sync.Known.mark_copies)
    return cfg


def load_config():
    return with_defaults(json.loads(config_path().read_text(encoding="utf-8")))


def save_config(cfg):
    """설정을 적는다. 쓰다가 끊겨 설정이 비면 다음에 켤 때 첫 실행 마법사가 뜨므로 바꿔 끼운다."""
    write_json(config_path(), cfg, 2)


def write_json(path, data, indent=1, tries=10):
    """옆에 다 쓴 뒤 바꿔 끼운다. 쓰다가 끊겨도 앞의 파일이 남는다."""
    tmp = path.with_name(path.name + ".tmp")
    try:
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=indent), encoding="utf-8")
        replace_wait(tmp, path, tries)
    finally:
        with contextlib.suppress(OSError):
            tmp.unlink(missing_ok=True)


def read_json(path):
    """설정 파일을 읽는다. 없거나 깨졌으면 {} (깨진 것은 이름에 .broken 을 붙여 남긴다). 설정 때문에 프로그램이 켜지지 않으면 안 된다."""
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except FileNotFoundError:
        return {}
    except (OSError, ValueError):
        with contextlib.suppress(OSError):
            os.replace(path, path.with_name(path.name + ".broken"))
        return {}


def shown_title(title):
    """대장의 제목을 화면에 보일 모습으로. 제목이 없는 장의 '(제목없음)' 은 대장에 한국어로 적혀 있어 영어 화면이면 바꿔 보인다."""
    return title.replace("(제목없음)", tr("(제목없음)"), 1) if title else title


def replace_wait(src, dst, tries=10):
    """src 를 dst 자리에 바꿔 끼운다. OneDrive 가 잠깐 잡고 있으면 조금 기다린다."""
    for left in range(tries, 0, -1):
        try:
            return os.replace(src, dst)
        except PermissionError:
            if left == 1:
                raise
            time.sleep(0.3)


# ---------- 같은 라이브러리를 쓰는 SlideLib 이 둘 켜졌는지 ----------
# 둘이 함께 스캔하면 서로의 등록을 모른 채 같은 슬라이드를 새 ID 로 또 등록한다. 켤 때 잠금 파일로 알아보고 알린다.

def lock_path(cfg):
    return Path(cfg["library_root"]) / "_index" / "slidelib.lock"


def pid_alive(pid):
    """이 PC 에서 그 프로세스가 아직 돌고 있는가."""
    import ctypes
    try:
        k = ctypes.windll.kernel32
        h = k.OpenProcess(0x1000, False, int(pid))   # PROCESS_QUERY_LIMITED_INFORMATION
        if not h:
            return False
        code = ctypes.c_ulong()
        ok = k.GetExitCodeProcess(h, ctypes.byref(code))
        k.CloseHandle(h)
        return bool(ok) and code.value == 259   # STILL_ACTIVE
    except (OSError, ValueError, TypeError, AttributeError):
        return False


def other_instance(cfg):
    """같은 라이브러리를 쓰는 다른 SlideLib 이 켜져 있으면 잠금 파일의 내용 {pid, host, at, exe}, 아니면 None.
    다른 PC 에서 쓴 잠금이면 살아 있는지 알 수 없으므로 그대로 돌려준다 (꺼질 때 지우지 못한 옛 것일 수도 있다)."""
    import socket
    try:
        info = json.loads(lock_path(cfg).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if info.get("host") != socket.gethostname():
        return info
    return info if info.get("pid") != os.getpid() and pid_alive(info.get("pid")) else None


def write_lock(cfg):
    import socket
    try:
        lock_path(cfg).write_text(json.dumps({"pid": os.getpid(), "host": socket.gethostname(), "at": now(), "exe": sys.executable},
                                             ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass


def remove_lock(cfg):
    """내가 쓴 잠금만 지운다 (다른 창이 쓴 것은 남긴다)."""
    try:
        if json.loads(lock_path(cfg).read_text(encoding="utf-8")).get("pid") == os.getpid():
            lock_path(cfg).unlink()
    except (OSError, ValueError):
        pass


def init_library(root):
    """라이브러리 폴더의 뼈대를 만든다. 이미 있는 것은 그대로 둔다 (기존 라이브러리를 골라도 된다)."""
    for sub in ("_index", "slides", "slides/_history", "thumbs", "thumbs/_history"):
        (Path(root) / sub).mkdir(parents=True, exist_ok=True)


def update_roots(cfg):
    """교체 대상 폴더의 절대 경로. 예전 설정의 상대 경로('26_0921')는 각 스캔 폴더 밑으로 해석한다."""
    roots = []
    for u in cfg["update_folders"]:
        if Path(u).is_absolute():
            roots.append(Path(u))
        else:
            roots += [Path(f) / u for f in cfg["scan_folders"] if (Path(f) / u).is_dir()]
    return roots


def is_updatable(cfg, path):
    return any(Path(path).is_relative_to(r) for r in update_roots(cfg))


def update_owner(cfg, path):
    """그 폴더·덱을 교체 대상으로 만든 설정의 폴더(자기 자신이거나 상위 폴더). 교체 대상이 아니면 None."""
    return next((r for r in update_roots(cfg) if Path(path).is_relative_to(r)), None)


def minimal_folders(folders):
    """폴더 목록에서 다른 폴더 안에 든 것을 뺀다. 상위 폴더가 대상이면 그 아래는 따로 적지 않아도 된다."""
    paths = list(dict.fromkeys(Path(f) for f in folders))
    return [str(p) for p in paths if not any(p != q and p.is_relative_to(q) for q in paths)]


def deck_abs(cfg, path):
    """대장의 덱 경로를 실제 파일 경로로. 대장에는 절대 경로를 적는다 (예전 기록의 상대 경로도 받는다)."""
    if Path(path).is_absolute():
        return Path(path)
    for folder in cfg["scan_folders"]:
        if (Path(folder) / path).exists():
            return Path(folder) / path
    raise FileNotFoundError(path)


def short(cfg, path):
    """화면·엑셀에 보여 줄 짧은 경로: 스캔 폴더 기준 상대 경로. 스캔 폴더가 여러 개면 폴더 이름을 앞에 붙인다."""
    if path == "라이브러리":   # 덱이 아니라 라이브러리 원본을 고쳐 올린 개정의 출처
        return tr(path)
    if not path or not Path(path).is_absolute():
        return path
    for folder in cfg["scan_folders"]:
        if Path(path).is_relative_to(folder):
            rel = str(Path(path).relative_to(folder))
            return rel if len(cfg["scan_folders"]) == 1 else f"[{Path(folder).name}] {rel}"
    return path


def connect(cfg):
    db = sqlite3.connect(Path(cfg["library_root"]) / "_index" / "slidelib.db")
    db.executescript(SCHEMA)
    # 나중에 추가된 열 (예전 대장에는 없으므로 붙여 준다)
    cols = {r[1] for r in db.execute("PRAGMA table_info(slides)")}
    if "category" not in cols:      # 분류: ID 와 따로 두고 나중에 고칠 수 있다
        db.execute("ALTER TABLE slides ADD COLUMN category TEXT")
        db.execute("UPDATE slides SET category = prefix")
    if "text" not in cols:          # 검색용 본문 (현재 Rev)
        db.execute("ALTER TABLE slides ADD COLUMN text TEXT")
    if "keywords" not in cols:      # 사용자가 붙이는 것: 키워드(쉼표로 구분), 메모. 그리고 슬라이드 크기 "가로x세로"(pt, 현재 Rev)
        db.execute("ALTER TABLE slides ADD COLUMN keywords TEXT")
        db.execute("ALTER TABLE slides ADD COLUMN memo TEXT")
        db.execute("ALTER TABLE slides ADD COLUMN size TEXT")
    if "role" not in cols:          # 사용자가 정한 역할: 덱의 이야기에서 맡는 자리 (현황·문제점·대안·계획·효과·결론·참고). 제안은 여기 적지 않는다
        db.execute("ALTER TABLE slides ADD COLUMN role TEXT")
    if "skipped" not in {r[1] for r in db.execute("PRAGMA table_info(decks)")}:   # 표지·목차·간지처럼 등록하지 않는 슬라이드 수
        db.execute("ALTER TABLE decks ADD COLUMN skipped INTEGER DEFAULT 0")
    if "reason" not in {r[1] for r in db.execute("PRAGMA table_info(removed)")}:   # 제외한 까닭: manual(직접) / folder(스캔 폴더를 뺄 때 자동)
        db.execute("ALTER TABLE removed ADD COLUMN reason TEXT")
    if "rules" not in {r[1] for r in db.execute("PRAGMA table_info(deck_cache)")}:   # 덱을 읽을 때 쓴 업무 규칙. 규칙이 바뀌면 다시 읽는다
        db.execute("ALTER TABLE deck_cache ADD COLUMN rules TEXT")
    db.commit()
    db.create_function("short", 1, lambda p: short(cfg, p))
    db.create_function("state_label", 1, state_label)
    db.create_function("shown", 1, lambda x: tr(x) if x else x)   # 대장에 한국어로 적은 값(상태·판별 근거)을 화면의 말로
    db.create_function("shown_title", 1, shown_title)
    return db


def now():
    return time.strftime("%Y-%m-%d %H:%M:%S")


def log(db, action, slide_id="", deck_path="", detail=""):
    db.execute("INSERT INTO log VALUES (?,?,?,?,?)", (now(), action, slide_id, deck_path, detail))


# ---------- 스캔 ----------

def rescan_usages(db, cfg):
    """스캔 폴더의 덱을 읽어 decks, usages 를 새로 만든다 (덱 파일은 수정하지 않는다). 반환: 건너뛴 파일 [(경로, 사유)]

    실제 일은 slidelib_sync 가 한다. 바뀌지 않은 덱은 캐시에서 읽으므로 빠르다.
    """
    import slidelib_sync   # 서로 불러 쓰는 모듈이라 여기서 가져온다
    return slidelib_sync.refresh_usages(cfg, db)


WHERE_USED_NAMES = ("사용처.xlsx", "where-used.xlsx")   # 언어마다의 파일 이름


def export_where_used(db, out):
    """사용처 엑셀을 쓴다. 반환: 썼는가. 엑셀에서 열어 두었거나 쓸 수 없으면 False (있던 파일은 그대로 두고 오류를 내지 않는다.
    이것 때문에 이미 끝난 일의 결과가 사라지거나 다음 일이 멈추면 안 된다)."""
    wb = Workbook()
    head, bold = PatternFill("solid", fgColor="DDDDDD"), Font(bold=True)

    def sheet(ws, header, rows, widths):
        ws.append(header)
        for c in ws[1]:
            c.font, c.fill = bold, head
        for r in rows:
            ws.append(list(r))
        for i, w in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    ws = wb.active
    ws.title = tr("슬라이드 목록")
    sheet(ws, ["ID", tr("제목"), tr("현재 Rev"), tr("상태"), tr("사용 덱 수"), tr("사용 횟수"), tr("구버전 사용 횟수"), tr("그중 교체 대상 덱"), tr("라이브러리 파일")],
          db.execute("""
              SELECT s.slide_id, shown_title(s.title), s.current_rev, shown(s.status),
                     COUNT(DISTINCT u.deck_path), COUNT(u.deck_path),
                     COALESCE(SUM(u.state = '구버전'), 0), COALESCE(SUM(u.state = '구버전' AND d.updatable = 1), 0), s.file
              FROM slides s LEFT JOIN usages u ON u.slide_id = s.slide_id LEFT JOIN decks d ON d.path = u.deck_path
              GROUP BY s.slide_id ORDER BY s.prefix, s.seq"""),
          [14, 46, 9, 8, 10, 10, 14, 16, 22])

    ws = wb.create_sheet(tr("사용처"))
    sheet(ws, ["ID", tr("제목"), tr("덱"), tr("슬라이드 번호"), tr("덱에 든 Rev"), tr("현재 Rev"), tr("상태"), tr("판별 근거"), tr("교체 대상 덱"), tr("전체 경로")],
          db.execute("""
              SELECT u.slide_id, shown_title(s.title), short(u.deck_path), u.slide_index, u.rev, s.current_rev, state_label(u.state), shown(u.basis),
                     CASE d.updatable WHEN 1 THEN 'O' ELSE '' END, u.deck_path
              FROM usages u JOIN slides s ON s.slide_id = u.slide_id JOIN decks d ON d.path = u.deck_path
              ORDER BY s.prefix, s.seq, u.deck_path, u.slide_index"""),
          [14, 46, 70, 12, 11, 9, 12, 10, 12, 60])

    ws = wb.create_sheet(tr("개정 이력"))
    sheet(ws, ["ID", "Rev", tr("처음 나온 날짜"), tr("출처 덱"), tr("번호"), tr("보관 파일")],
          db.execute("SELECT slide_id, rev, first_seen, short(source_deck), source_index, file FROM revisions ORDER BY slide_id, rev"),
          [14, 6, 14, 70, 6, 34])
    tmp = Path(out).with_name(f"~{Path(out).stem}.tmp")
    try:
        wb.save(tmp)
        replace_wait(tmp, out)
        for name in WHERE_USED_NAMES:   # 언어를 바꾸기 전에 쓰던 이름의 파일은 더 갱신되지 않으므로 지운다
            if name != Path(out).name and Path(out).name in WHERE_USED_NAMES:
                with contextlib.suppress(OSError):
                    Path(out).with_name(name).unlink(missing_ok=True)
        return True
    except OSError:
        return False
    finally:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
