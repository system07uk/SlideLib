"""SlideLib 명령형 도구.

    python slidelib.py sync [--apply]              스캔 = 등록까지: 새 슬라이드 등록, 덱에서 고친 것은 새 Rev, 작업 덱에 태그
    python slidelib.py status                      스캔하고 현황을 보여준다 (사용처.xlsx 갱신)
    python slidelib.py checkin [ID ...] [--apply]  라이브러리 파일(slides\\ID.pptx)을 고친 것을 새 Rev 로 올린다
    python slidelib.py promote <덱> [--apply]      덱 안에서 고친 슬라이드를 새 Rev 로 올린다
    python slidelib.py remove <ID ...> [--apply]   라이브러리에서 뺀다 (파일은 _removed 에 보관)
    python slidelib.py removed                     제외한 슬라이드 목록
    python slidelib.py restore <ID ...> [--apply]  제외한 슬라이드를 되살린다
    python slidelib.py update [--deck 덱] [--id ID] [--include-modified] [--apply]
                                                   구버전 슬라이드를 라이브러리 최신본으로 교체한다

--apply 가 없으면 무엇을 할지만 보여주고 아무것도 수정하지 않는다.
덱을 수정하기 전에는 항상 라이브러리의 _backup 폴더에 백업하고, 검증에 실패하면 되돌린다.
"""
import argparse
import collections
import ctypes
import datetime
import hashlib
import json
import os
import posixpath
import re
import shutil
import socket
import sqlite3
import stat
import subprocess
import sys
import time
import unicodedata
import uuid
import zipfile
from pathlib import Path
from urllib.parse import unquote

import register_initial as ri
import slidelib_db as sdb
from scan_folder import ONLINE_ONLY, slide_info
from slidelib_scan import _rels, scan_deck
from slidelib_i18n import tr


def drop_if_empty(folder):
    """빈 폴더를 지운다. OneDrive 폴더는 읽기 전용 표시가 붙어 있어 그냥은 지워지지 않을 수 있다. 못 지워도 문제는 아니다."""
    try:
        if not any(folder.iterdir()):
            os.chmod(folder, stat.S_IWRITE)
            folder.rmdir()
    except OSError:
        pass


def is_open(path, opened=None):
    """파일이 PowerPoint 에 열려 있는가.

    1) PowerPoint 가 파일을 열면 같은 폴더에 ~$ 로 시작하는 잠금 파일이 생긴다.
    2) 그런데 OneDrive 자동 저장으로 연 덱은 잠금 파일이 생기지 않을 수 있다. 그 상태에서 덱에 태그를 적으면 PowerPoint 가 나중에
       자기가 들고 있던 옛 내용으로 덮어써 태그가 되돌아간다 (실제로 14장의 태그가 되돌아간 적이 있다).
       그래서 실행 중인 PowerPoint 에도 열린 파일을 묻는다 (PowerPoint 를 새로 띄우지는 않는다).
    opened: open_in_powerpoint() 의 결과. 여러 파일을 볼 때는 한 번만 물어 넘긴다. 없으면 여기서 묻는다.
    """
    path = Path(path)
    if any(q.name in ("~$" + path.name, "~$" + path.name[2:]) for q in path.parent.glob("~$*")):
        return True
    # 같은 덱인지 확실하지 않은 주소(None)도 열린 것으로 본다: 열려 있는데 파일을 고치면 PowerPoint 가 나중에 옛 내용으로 덮어쓴다
    return any(match_open(path, o) is not False for o in (open_in_powerpoint() if opened is None else opened))


def open_in_powerpoint():
    """실행 중인 PowerPoint 에 열려 있는 파일들 (로컬 경로, OneDrive 는 웹 주소). PowerPoint 가 꺼져 있거나 응답하지 않으면 빈 목록."""
    import slidelib_ppt   # slidelib_ppt 가 이 모듈을 쓰므로 여기서 부른다
    return slidelib_ppt.open_files()


def sync_roots():
    """이 PC 의 OneDrive 동기화 폴더: [(웹 주소의 앞부분, 로컬 폴더)]. OneDrive 가 레지스트리에 적어 둔 것이다."""
    import winreg
    out = []
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\SyncEngines\Providers\OneDrive") as top:
            for i in range(winreg.QueryInfoKey(top)[0]):
                try:
                    with winreg.OpenKey(top, winreg.EnumKey(top, i)) as k:
                        pair = (winreg.QueryValueEx(k, "UrlNamespace")[0], winreg.QueryValueEx(k, "MountPoint")[0])
                        try:   # 라이브러리 안의 한 폴더만 동기화한 것: 주소는 라이브러리의 맨 위인데 로컬 자리는 그 폴더라 곧바로 이어지지 않는다
                            if winreg.QueryValueEx(k, "IsFolderScope")[0]:
                                continue
                        except OSError:
                            pass
                except OSError:
                    continue
                if all(pair) and pair not in out:
                    out.append(pair)
    except OSError:
        pass
    return out


def path_parts(text):
    return [unicodedata.normalize("NFC", x).casefold() for x in re.split(r"[\\/]+", str(text)) if x]


def same_path(a, b):
    """두 로컬 경로가 같은 파일인가 (대소문자, 드라이브 별칭 등으로 달리 적혀 있어도)."""
    if path_parts(os.path.abspath(a)) == path_parts(os.path.abspath(b)):
        return True
    if path_parts(a)[-1:] != path_parts(b)[-1:]:
        return False
    try:
        return os.path.samefile(a, b)
    except OSError:
        return False


def match_open(path, full_name):
    """로컬 경로와 PowerPoint 가 알려 준 이름(로컬 경로 또는 OneDrive 웹 주소)이 같은 파일인가: True / False / None(확실하지 않음).

    예전에는 파일 이름과 바로 위 폴더 이름만 같으면 같다고 보았다. 그러면 0901\\final\\R.pptx 를 열어 둔 채 0902\\final\\R.pptx 를 고칠 때
    열려 있는 엉뚱한 덱이 바뀐다.
    """
    if "://" not in str(full_name):
        return same_path(path, full_name)
    unsure = False
    for name in dict.fromkeys((unquote(str(full_name).split("?")[0]), str(full_name).split("?")[0])):   # 주소가 %20 꼴인지 그대로인지 알 수 없어 둘 다 본다
        original = [x for x in re.split(r"[\\/]+", name) if x]
        url = path_parts(name)
        for root, mount in sorted(sync_roots(), key=lambda r: -len(r[0])):
            ns = path_parts(unquote(root))
            if url[:len(ns)] != ns:
                continue
            rest = original[len(ns):]
            if "docs.live.net" in ns[-1] and rest and re.fullmatch(r"[0-9a-fA-F]{8,}", rest[0]):
                rest = rest[1:]   # 개인용 OneDrive 는 주소에 계정 번호가 끼어 있다
            local = Path(mount, *rest)
            if local.exists():
                return same_path(path, local)
        unsure |= url[-1:] == path_parts(path)[-1:]
    # 로컬 자리를 알 수 없는 주소다 (동기화하지 않는 곳의 문서, 공유 폴더의 바로 가기 등). 경로의 끝이 같아도 다른 문서일 수 있으므로
    # 같다고 하지 않는다. 파일 이름이 같으면 이 덱일 수도 있으니 파일도 고치지 않게 '확실하지 않음'으로 한다
    return None if unsure else False


def same_file(path, full_name):
    """PowerPoint 에 열린 그 문서가 이 덱임이 확실한가."""
    return match_open(path, full_name) is True


# ---------- 라이브러리 폴더 옮기기 ----------
# 대장 안의 파일 경로는 모두 라이브러리 기준 상대 경로이고(slides/…, thumbs/…), 백업·제외 보관도 라이브러리 폴더에서 찾는다.
# 그래서 폴더를 통째로 옮기고 설정의 library_root 만 바꾸면 된다.

def library_move_problem(cfg, old, new):
    """라이브러리를 old → new 로 옮길 수 없는 까닭. 옮겨도 되면 빈 문자열."""
    if new == old:
        return tr("지금 있는 곳과 같습니다.")
    if new.is_relative_to(old):
        return tr("라이브러리 폴더 안으로는 옮길 수 없습니다.")
    if new.exists() and (not new.is_dir() or any(new.iterdir())):
        return (tr("고른 폴더가 비어 있지 않습니다:\n{new}\n\n고른 폴더가 그대로 라이브러리 폴더가 되므로, 비어 있는 폴더를 고르세요. 폴더 고르기 창의 [새 폴더]로 만들어 골라도 됩니다.").format(new=new))
    scan = next((s for s in cfg["scan_folders"] if new.is_relative_to(s) or Path(s).is_relative_to(new)), None)
    if scan:
        return tr("발표자료 폴더(스캔 폴더)와 겹칩니다:\n{scan}\n\n라이브러리의 1장짜리 원본 파일을 발표자료로 읽게 되므로, 라이브러리는 발표자료 폴더 밖에 둡니다.").format(scan=scan)
    locks = [p.name for p in old.rglob("~$*")]
    if locks:
        return tr("PowerPoint·엑셀에서 라이브러리의 파일을 열어 둔 것 같습니다:\n") + "\n".join(locks[:5]) + tr("\n\n닫은 뒤에 해 주세요.")
    cloud = [p for p in old.rglob("*") if p.is_file() and p.stat().st_file_attributes & ONLINE_ONLY]
    if cloud:
        return (tr("OneDrive 에만 있고 이 PC 에는 없는 파일이 {0}개 있습니다.\n라이브러리 폴더를 탐색기에서 오른쪽 클릭해 '이 장치에 항상 유지'로 받은 뒤에 옮기세요.").format(len(cloud)))
    return ""


def copy_library(old, new, progress=None, cancelled=None):
    """다른 드라이브로 옮길 때: 라이브러리를 복사하고 파일 수·크기를 확인한다. 반환: 빈 문자열(성공) 또는 실패 까닭.

    멈추거나 실패하면 복사한 것을 지운다 (사용자가 골라 둔 빈 폴더는 남긴다). 원래 폴더는 건드리지 않는다 (지우는 것은 확인한 뒤 부른 쪽이 한다).
    progress(끝난 수, 전체, 설명), cancelled() → True 면 멈춘다.
    """
    files = [p for p in old.rglob("*") if p.is_file()]
    existed = new.exists()
    try:
        for d in [old, *(p for p in old.rglob("*") if p.is_dir())]:   # 빈 폴더도 그대로 만든다
            (new / d.relative_to(old)).mkdir(parents=True, exist_ok=True)
        for i, src in enumerate(files):
            if cancelled and cancelled():
                raise InterruptedError(tr("멈췄습니다. 원래 라이브러리는 그대로입니다."))
            shutil.copy2(src, new / src.relative_to(old))
            if progress:
                progress(i + 1, len(files), str(src.relative_to(old)))
        bad = [str(f.relative_to(old)) for f in files
               if not (new / f.relative_to(old)).is_file() or (new / f.relative_to(old)).stat().st_size != f.stat().st_size]
        if bad:
            raise OSError(tr("복사한 파일이 원래 파일과 다릅니다: ") + ", ".join(bad[:3]))
        return ""
    except (OSError, InterruptedError) as e:
        for p in list(new.iterdir()) if existed and new.is_dir() else []:   # 골라 둔 폴더는 남기고 안에 복사한 것만 지운다
            if p.is_dir():
                shutil.rmtree(p, ignore_errors=True)
            else:
                p.unlink(missing_ok=True)
        if not existed:
            shutil.rmtree(new, ignore_errors=True)
        return str(e)


def keep_on_device(paths):
    """OneDrive 의 '이 장치에 항상 유지'와 같다: 파일을 고정(attrib +P -U)해 OneDrive 가 이 PC 로 받아 두게 한다.

    받는 것은 OneDrive 가 뒤에서 한다 (이 함수는 바로 끝난다). 다 받으면 온라인 전용 표시가 없어지고, 다음 확인 때 읽힌다.
    반환: 고정하지 못한 [(파일, 까닭)]
    """
    failed = []
    for p in paths:
        r = subprocess.run(["attrib", "+P", "-U", str(p)], capture_output=True, text=True,
                           creationflags=subprocess.CREATE_NO_WINDOW)   # exe 로 묶었을 때 명령 창이 깜빡이지 않게
        if r.returncode or r.stdout.strip() or r.stderr.strip():   # attrib 은 실패해도 0 을 돌려주고 글로만 알릴 때가 있다
            failed.append((str(p), (r.stdout or r.stderr).strip() or tr("attrib 종료 코드 {0}").format(r.returncode)))
    return failed


def is_online_only(path):
    """OneDrive 에만 있어 이 PC 에 내용이 없는 파일인가."""
    try:
        return bool(Path(path).stat().st_file_attributes & ONLINE_ONLY)
    except OSError:
        return False


def remove_tree(path):
    """폴더를 통째로 지운다. OneDrive 폴더의 읽기 전용 표시 때문에 못 지우는 것은 표시를 풀고 다시 지운다."""
    def retry(func, p, _):
        os.chmod(p, stat.S_IWRITE)
        func(p)

    shutil.rmtree(path, onexc=retry)


def backup(lib, path, stamp, content=None):
    """덱을 고치기 직전에 통째로 복사해 둔다. 방금 한 작업을 되돌리는 용도이므로 덱마다 가장 최근 것 하나만 남긴다.
    content: 덱 파일 대신 백업으로 둘 파일 (PowerPoint 에 열린 덱은 열린 문서의 그때 상태를 떠낸 것을 둔다).

    그보다 앞선 상태는 OneDrive 의 버전 기록으로 되살릴 수 있다 (사용자 결정).
    폴더 이름 끝에 덱 경로의 해시를 붙여, 이름이 같은 다른 폴더의 덱과 섞이지 않게 한다.
    """
    key = hashlib.sha1(str(path.resolve()).lower().encode("utf-8")).hexdigest()[:8]
    dest = lib / "_backup" / f"{stamp}_{key}" / path.name
    dest.parent.mkdir(parents=True, exist_ok=True)
    copy_wait(content or path, dest)
    for folder in (lib / "_backup").iterdir():
        old = folder / path.name
        # 해시가 없는 폴더는 예전 방식의 백업이다. 파일 이름이 같으면 같은 덱으로 본다
        same_deck = folder.name.endswith("_" + key) or re.fullmatch(r"\d{8}_\d{6}", folder.name)
        if folder.is_dir() and old != dest and old.exists() and same_deck:
            old.unlink()
            drop_if_empty(folder)
    return dest

def backup_key(path):
    return hashlib.sha1(str(Path(path).resolve()).lower().encode("utf-8")).hexdigest()[:8]


def list_backups(db, lib):
    """덱 백업 목록, 최근 것부터: [{"deck": 덱 경로, "file": 백업 파일, "at": 백업한 때(datetime), "what": 그때 한 일, "edited": 그 뒤에 덱이 또 바뀌었나}]

    덱을 고칠 때마다 직전 상태를 덱마다 1개씩 남겨 둔 것이다. 어느 덱의 백업인지는 폴더 이름 끝의 해시로 찾는다.
    """
    decks = {r[0] for r in db.execute("SELECT path FROM decks")} | {r[0] for r in db.execute("SELECT DISTINCT deck_path FROM log")}
    by_key = {backup_key(d): d for d in decks if d and Path(d).is_absolute()}
    out = []
    for folder in (lib / "_backup").iterdir() if (lib / "_backup").exists() else []:
        m = re.fullmatch(r"(\d{8}_\d{6})_([0-9a-f]{8})", folder.name)
        deck = by_key.get(m.group(2)) if m else None
        f = folder / Path(deck).name if deck else None
        if f is None or not f.exists():
            continue
        at = datetime.datetime.strptime(m.group(1), "%Y%m%d_%H%M%S")
        did = collections.Counter(a for (a,) in db.execute("SELECT action FROM log WHERE deck_path = ? AND detail LIKE ?", (deck, f"%{folder.name}%")))
        ids = [s for (s,) in db.execute("SELECT DISTINCT slide_id FROM log WHERE deck_path = ? AND detail LIKE ? AND slide_id != ''", (deck, f"%{folder.name}%"))]
        what = ", ".join(tr("{a} {n}건").format(a=tr(a), n=n) if n > 1 else tr(a) for a, n in did.items()) + (f" ({', '.join(ids[:4])}{' …' if len(ids) > 4 else ''})" if ids else "")
        edited = Path(deck).exists() and Path(deck).stat().st_mtime > at.timestamp() + 180
        out.append({"deck": deck, "file": f, "at": at, "what": what or tr("덱 수정"), "edited": edited, "gone": not Path(deck).exists()})
    return sorted(out, key=lambda b: b["at"], reverse=True)


def restore_backup(cfg, db, lib, deck, file):
    """덱을 백업으로 되돌린다. 지금의 덱은 새 백업이 된다(맞바꿈). 그래서 되돌린 것을 다시 되돌릴 수 있다. 반환: 새 백업 파일"""
    deck, file = Path(deck), Path(file)
    if not file.exists():
        raise SystemExit(tr("백업 파일을 찾을 수 없습니다."))
    if deck.exists() and is_open(deck):
        raise SystemExit(tr("덱이 PowerPoint 에서 열려 있습니다. 백업으로 되돌리려면 덱을 닫고 다시 해 주세요.\n"
                         "(열린 채로 한 교체·빼기는 PowerPoint 에서 Ctrl+Z 로 되돌릴 수 있습니다)"))
    try:
        work = ri.TMP / "edit"
        work.mkdir(parents=True, exist_ok=True)
        held = work / ("restore_" + backup_key(deck) + file.suffix)
        copy_wait(file, held)                      # 백업을 먼저 빼 둔다 (아래에서 덱마다 1개만 남기면서 지워진다)
        bak = backup(lib, deck, time.strftime("%Y%m%d_%H%M%S")) if deck.exists() else None
        try:
            put_file(held, deck)
        except OSError:   # 덱은 그대로다. 위에서 지워진 백업을 다시 놓아 나중에 또 되돌릴 수 있게 한다
            file.parent.mkdir(parents=True, exist_ok=True)
            copy_wait(held, file)
            raise
        held.unlink(missing_ok=True)
    except OSError as e:
        raise SystemExit(tr("되돌리지 못했습니다 ({0})").format(why(e)))
    sdb.log(db, "되돌림", deck_path=str(deck), detail=tr("{0} 의 백업으로 되돌림").format(file.parent.name) + (tr(". 되돌리기 전의 덱은 백업 {bak}").format(bak=bak) if bak else ""))
    db.commit()
    return bak


HOLD_SECONDS = 20   # 라이브러리 파일을 옮길 때, 다른 프로그램이 잡고 있으면 기다리는 시간
PUT_SECONDS = 90    # 덱에 덮어쓸 때 기다리는 시간


def copy_wait(src, dst, seconds=90):
    """파일을 복사한다. 방금 저장된 파일은 PowerPoint·OneDrive 가 잠깐 잡고 있을 수 있어, 풀릴 때까지 다시 시도한다.

    도중에 실패하면 Windows 가 dst 를 지운다. 그래서 있는 파일(덱)에 덮어쓸 때는 이것이 아니라 put_file 을 쓴다.
    """
    deadline = time.time() + seconds
    while True:
        try:
            shutil.copy2(src, dst)
            return
        except PermissionError:
            if time.time() > deadline:
                raise
            time.sleep(2)


def move_wait(src, dst, seconds=None):
    """같은 드라이브 안에서 파일을 옮긴다 (dst 가 있으면 바꿔 놓는다). OneDrive 가 잠깐 잡고 있으면 풀릴 때까지 다시 시도한다."""
    deadline = time.time() + (HOLD_SECONDS if seconds is None else seconds)
    while True:
        try:
            os.replace(src, dst)
            return
        except PermissionError:
            if time.time() > deadline:
                raise
            time.sleep(1)


PINNED = 0x80000


def put_file(src, dst, seen=None):
    """src 의 내용을 dst 에 놓는다. 중간에 실패하거나 전원이 꺼져도 dst 는 앞의 것 그대로거나 새것이지, 없어지거나 반쯤 쓰이지 않는다.

    같은 폴더에 다 써 놓은 뒤 이름을 바꿔 끼운다. 이름이 .tmp 로 끝나 스캔과 OneDrive 는 이 파일을 보지 않는다.
    seen: 작업을 시작할 때의 dst 의 (수정 시각, 크기). 바꿔 끼우기 직전에 다시 보고, 달라졌으면(그 사이 사용자가 저장함) 놓지 않는다.
    """
    src, dst = Path(src), Path(dst)
    tmp = dst.with_name(f"~slidelib_{backup_key(dst)}.tmp")
    try:
        copy_wait(src, tmp, PUT_SECONDS)
        os.chmod(tmp, stat.S_IWRITE)
        with open(tmp, "r+b") as f:
            os.fsync(f.fileno())
        if tmp.stat().st_size != src.stat().st_size:
            raise OSError(tr("복사한 파일이 원래 파일과 다릅니다: ") + dst.name)
        deadline = time.time() + PUT_SECONDS
        while True:
            if seen is not None:
                st = dst.stat()
                if (st.st_mtime, st.st_size) != tuple(seen):
                    raise RuntimeError(tr("작업하는 사이에 덱이 바뀌어 덮어쓰지 않았습니다. 다시 스캔한 뒤 해 주세요"))
            try:
                pinned = dst.exists() and dst.stat().st_file_attributes & PINNED
                os.replace(tmp, dst)
                if pinned:   # OneDrive 의 '이 장치에 항상 유지' 표시를 이어받는다
                    ctypes.windll.kernel32.SetFileAttributesW(str(dst), dst.stat().st_file_attributes | PINNED)
                return
            except PermissionError:
                if time.time() > deadline:
                    raise
                time.sleep(2)
    finally:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass


def drive_of(path):
    return os.path.splitdrive(os.path.abspath(path))[0].lower()


def shift(src, dst):
    """파일을 옮긴다. 다른 드라이브 사이(변환한 파일을 두는 임시 폴더 → 라이브러리)면 복사한 뒤 지운다."""
    if drive_of(src) == drive_of(dst):
        move_wait(src, dst)
    else:
        put_file(src, dst)
        unlink_quiet(src)


def unlink_quiet(path):
    """파일을 지운다 (읽기 전용이어도). 못 지워도 오류를 내지 않는다. 반환: 이제 없는가"""
    path = Path(path)
    try:
        path.unlink(missing_ok=True)
        return True
    except PermissionError:
        try:
            os.chmod(path, stat.S_IWRITE)
            path.unlink(missing_ok=True)
            return True
        except OSError:
            return False
    except OSError:
        return False


NOT_READY = ("앞서 하던 일이 끝나지 않았거나 제자리로 돌려놓지 못한 파일이 있어 지금은 할 수 없습니다. "
             "라이브러리의 파일을 열어 둔 프로그램을 닫고 잠시 뒤 다시 해 주세요")


def require_ready(db, lib):
    """라이브러리 파일을 고치는 일을 시작하기 전에: 앞서 끊긴 일을 마무리한다. 마무리하지 못하면 시작하지 않는다."""
    if recover_moves(db, lib):
        raise SystemExit(tr(NOT_READY))


class Moves:
    """라이브러리 파일을 여러 개 옮기는 일. 대장과 함께 '모두 되거나, 아무것도 안 된 것'이 되게 한다.

    쓰는 차례: move/drop … → 대장을 고침 → confirm(db) → db.commit() → finish(). 그 전에 실패하면 db.rollback() 뒤 undo().
    한 가지를 옮기기 직전마다 무엇을 할지 _index/moves_*.txt 에 한 줄씩 적는다. 중간에 프로그램이 꺼지거나 되돌리지 못하면 이 기록이 남고,
    recover_moves 가 그것을 보고 대장이 확정됐으면 뒷정리를, 아니면 파일을 되돌린다.
    되돌리지 못한 기록이 남아 있는 동안에는 새 일을 시작하지 않는다 (여기서 오류를 낸다). 그 사이에 다른 일이 확정되면
    나중에 옛 기록으로 되돌리다가 새 파일을 망칠 수 있기 때문이다.
    """

    def __init__(self, lib, db):
        self.lib, self.db = Path(lib), db
        if recover_moves(db, lib):
            raise RuntimeError(tr(NOT_READY))
        self.token = uuid.uuid4().hex[:12]
        self.steps, self.count = [], 0   # 기록에 적은 것: (move|drop, 앞 자리, 새 자리) 또는 (made, 파일)
        self.journal = self.lib / "_index" / f"moves_{self.token}.txt"
        self.file = None

    def _note(self, *what):
        if self.file is None:
            self.journal.parent.mkdir(parents=True, exist_ok=True)
            self.file = open(self.journal, "w", encoding="ascii")   # 일하는 동안 열어 둔다: 하고 있는 일을 다른 프로그램이 되돌리지 못한다
            self._note("head", self.token, socket.gethostname())
        self.file.write(json.dumps(what) + "\n")   # 한글도 \\uXXXX 로 적어, 적다가 끊긴 줄이 있어도 앞줄은 읽힌다
        self.file.flush()
        os.fsync(self.file.fileno())

    def _plan(self, kind, *paths):
        self._note(kind, *(pack_path(self.lib, p) for p in paths))
        self.steps.append((kind, *(Path(p) for p in paths)))

    def close(self):
        if self.file is not None:
            self.file.close()
            self.file = None

    def _move(self, src, dst):
        shift(src, dst)

    def making(self, path):
        """이제 새로 만들 파일. 되돌릴 때 지운다."""
        self._plan("made", path)

    def drop(self, path):
        """파일을 없앤다. finish() 까지는 옆에 비켜 둔다."""
        path = Path(path)
        self.count += 1
        aside = path.with_name(f"~old{self.count}_{self.token}_{path.name}")
        self._plan("drop", path, aside)
        self._move(path, aside)

    def move(self, src, dst):
        src, dst = Path(src), Path(dst)
        dst.parent.mkdir(parents=True, exist_ok=True)   # 새 라이브러리에는 slides\\_history 가 아직 없다
        if dst.exists():
            self.drop(dst)
        self._plan("move", src, dst)
        self._move(src, dst)

    def confirm(self, db):
        """대장을 확정하기 직전에 부른다. 이 표시가 대장에 남아 있으면 확정된 일이다."""
        db.execute("INSERT INTO moves_done VALUES (?, 'committed')", (self.token,))

    def undo(self):
        """되돌린다. 반환: 되돌리지 못했으면 알릴 말 ("" = 모두 제자리)."""
        if self.file is None:
            return ""   # 아직 아무것도 하지 않았다
        kept = []
        ok = roll_back(self.lib, self.steps, set(), self._note, kept)
        self.close()
        if ok:
            if settle(self.db, self.token, kept):
                unlink_quiet(self.journal)
            return ""
        return tr("다른 프로그램이 잡고 있어 제자리로 돌려놓지 못한 파일이 있습니다. 그 프로그램을 닫고 SlideLib 을 다시 켜면 돌려놓습니다")

    def finish(self):
        self.close()
        if all([unlink_quiet(s[2]) for s in self.steps if s[0] == "drop"]):   # 못 지운 것이 있으면 기록을 남겨 다음에 지운다
            unlink_quiet(self.journal)


def pack_path(lib, path):
    """기록에 적을 경로: 라이브러리 안이면 상대 경로로 (그 사이 라이브러리 폴더를 옮겨도 찾을 수 있게)."""
    path, lib = Path(os.path.abspath(path)), Path(os.path.abspath(lib))
    return ["lib", path.relative_to(lib).as_posix()] if path.is_relative_to(lib) else ["abs", str(path)]


def set_aside(lib, path, kept):
    """어디에 두어야 할지 알 수 없는 파일을 라이브러리의 _recovered 폴더로 옮긴다 (지우지 않는다)."""
    dest = Path(lib) / "_recovered" / time.strftime("%Y%m%d_%H%M%S") / f"{len(kept) + 1}_{path.name}"
    dest.parent.mkdir(parents=True, exist_ok=True)
    shift(path, dest)
    kept.append(str(dest))


def roll_back(lib, steps, undone, note, kept):
    """옮긴 것을 끝에서부터 되돌린다. 하나라도 막히면 거기서 멈춘다: 차례를 건너뛰면 앞뒤 파일이 뒤섞인다. 반환: 다 되돌렸는가

    undone: 이미 되돌린 것의 차례. note("undone", 차례): 되돌릴 때마다 적는다. 되돌리다 꺼져도 이어서 할 수 있다.
    kept: 제자리를 알 수 없어 따로 둔 파일을 여기에 더한다.
    """
    try:
        for k in reversed(range(len(steps))):
            kind, src, dst = (*steps[k], None)[:3]
            if kind == "made" or k in undone:
                continue
            if dst.exists():
                if not undo_step(lib, src, dst, kept):
                    return False
            note("undone", k)
        # 새로 만든 사본은 맨 나중에 지운다 (옮겨진 뒤였다면 위에서 제 이름으로 돌아와 있다)
        if not all([unlink_quiet(s[1]) for s in steps if s[0] == "made"]):
            return False
        note("done")   # 기록 파일을 못 지워도 두 번 되돌리지 않게
        return True
    except OSError:
        return False


def undo_step(lib, src, dst, kept):
    """dst 로 옮긴 것을 src 로 돌려놓는다. 반환: dst 가 비었는가"""
    if src.exists():
        if drive_of(src) != drive_of(dst) and src.stat().st_size == dst.stat().st_size:
            return unlink_quiet(dst)   # 다른 드라이브로 복사만 하고 (또는 되돌리며 복사만 하고) 끊겼다: src 가 남길 것이다
        set_aside(lib, dst if drive_of(src) != drive_of(dst) else src, kept)   # 그 사이 누가 놓아둔 파일이다. 지우지 않고 비켜 둔다
        if not dst.exists():
            return True
    try:
        src.parent.mkdir(parents=True, exist_ok=True)
        shift(dst, src)
    except OSError:
        if pack_path(lib, src)[0] == "lib":
            raise
        set_aside(lib, dst, kept)   # 변환한 파일을 두던 임시 폴더가 없어졌다. 확정되지 않은 새 파일이므로 따로 둔다
    return not dst.exists()


def settle(db, token, kept):
    """되돌리기를 마친 일을 대장에 적는다. 지운 기록 파일을 OneDrive 가 되살려도 다시 되돌리지 않게 한다. 반환: 적었는가"""
    if db.in_transaction:
        return False
    try:
        db.execute("INSERT OR IGNORE INTO moves_done VALUES (?, 'undone')", (token,))
        if kept:
            sdb.log(db, "복구", detail=", ".join(kept))
        db.commit()
        return True
    except sqlite3.Error:   # 다른 창이 대장에 쓰는 중이다. 기록 파일을 남겨 두고 다음에 적는다
        db.rollback()
        return False


def recover_moves(db, lib):
    """파일을 옮기다 프로그램이 꺼졌거나 되돌리지 못한 일을 마무리한다 (Moves 참고). 켤 때와 새 일을 시작할 때 부른다.

    반환: 아직 끝나지 않은 일의 수. 0 이 아니면 새 일을 시작하면 안 된다.
    """
    lib = Path(lib)
    return sum(not recover_one(db, lib, journal) for journal in sorted((lib / "_index").glob("moves_*.txt")))


def recover_one(db, lib, journal):
    """기록 하나를 마무리한다. 반환: 새 일을 시작해도 되는가"""
    mine = journal.with_name(f"{journal.name.split('.')[0]}.{uuid.uuid4().hex[:6]}.txt")
    try:
        age = time.time() - journal.stat().st_mtime
        os.replace(journal, mine)   # 지금 하고 있는 일이면 기록 파일이 열려 있어 실패한다
        f = open(mine, "r+b")
    except OSError:
        return False
    with f:
        lines, good = [], 0
        for raw in f.read().splitlines(keepends=True):
            try:
                if not raw.endswith(b"\n"):
                    break
                lines.append(json.loads(raw))
                good += len(raw)
            except ValueError:
                break   # 적다가 꺼진 마지막 줄: 그 일은 아직 하지 않았다
        if not lines or lines[0][0] != "head":
            f.close()   # 시작하자마자 꺼졌다. 한 일이 없다
            unlink_quiet(mine)
            return True
        _, token, host = lines[0]
        if host != socket.gethostname() and age < 3600:
            return False   # 같은 라이브러리를 쓰는 다른 PC 가 지금 하고 있는 일일 수 있다
        try:
            how = db.execute("SELECT how FROM moves_done WHERE token = ?", (token,)).fetchone()
        except sqlite3.Error:   # 대장을 볼 수 없으면 확정됐는지 알 수 없다. 건드리지 않는다
            return False
        steps = [(x[0], *(lib / p[1] if p[0] == "lib" else Path(p[1]) for p in x[1:])) for x in lines if x[0] in ("move", "drop", "made")]
        kept, clean = [], True
        if how:
            if how[0] == "committed":   # 대장이 확정된 일: 비켜 둔 옛 파일만 지운다. 못 지워도 새 일을 막지는 않는다
                clean = all([unlink_quiet(s[2]) for s in steps if s[0] == "drop"])
        else:
            if not any(x[0] == "done" for x in lines):
                f.truncate(good)   # 깨진 줄 뒤에 이어 적으면 다음에 그 뒤를 읽지 못한다
                f.seek(good)

                def note(*what):
                    f.write(json.dumps(what).encode("ascii") + b"\n")
                    f.flush()
                    os.fsync(f.fileno())
                if not roll_back(lib, steps, {x[1] for x in lines if x[0] == "undone"}, note, kept):
                    return False
            clean = settle(db, token, kept)
    if clean:
        unlink_quiet(mine)
    return True


def export_or_tell(db, lib):
    """사용처 엑셀을 다시 쓴다. 엑셀에서 열어 두어 쓸 수 없으면 알리기만 한다 (하던 일은 이미 끝났다)."""
    if not sdb.export_where_used(db, lib / tr("사용처.xlsx")):
        print(tr(EXPORT_BUSY))


EXPORT_BUSY = "사용처 엑셀이 다른 프로그램에서 열려 있어 갱신하지 못했습니다. 닫은 뒤 다시 스캔하면 맞춰집니다"


def working_copy(deck_file):
    """덱을 고칠 때 쓰는 임시 복사본을 OneDrive 밖에 만든다. 반환: (복사본, 원본의 (수정 시각, 크기))

    OneDrive 폴더의 원본을 PowerPoint 로 직접 열어 저장하면, 저장 뒤 한동안 파일이 잡혀 있어 확인도 되돌리기도 실패할 수 있다
    (실제로 교체는 됐는데 오류 창이 뜬 적이 있다). 그래서 복사본에서 고치고 확인까지 끝낸 뒤 원본에 덮어쓴다.
    확인에 실패하면 원본은 손대지 않은 그대로다.
    """
    folder = ri.TMP / "edit"
    folder.mkdir(parents=True, exist_ok=True)
    tmp = folder / ("edit_" + hashlib.sha1(str(deck_file).lower().encode("utf-8")).hexdigest()[:10] + deck_file.suffix)
    st = deck_file.stat()
    copy_wait(deck_file, tmp)
    return tmp, (st.st_mtime, st.st_size)


def live_doc(deck_file, app=None):
    """덱이 이 PC 의 PowerPoint 에 열려 있으면 그 열린 문서, 아니면 None. PowerPoint 를 새로 띄우지 않는다 (app 을 주면 그 PowerPoint 에서 찾는다)."""
    import slidelib_ppt   # slidelib_ppt 가 이 모듈을 쓰므로 여기서 부른다
    return slidelib_ppt.find_live(deck_file, slidelib_ppt.live_decks(app))


def live_copy(pres, deck_file, name):
    """열린 문서의 지금 상태(저장 안 한 편집 포함)를 작업 폴더에 떠낸다. 반환: 그 파일. name: 쓰임새 (edit, snap, check, peek)"""
    import slidelib_ppt
    out = ri.TMP / "edit" / (f"{name}_" + hashlib.sha1(str(deck_file).lower().encode("utf-8")).hexdigest()[:10] + deck_file.suffix)
    out.unlink(missing_ok=True)
    slidelib_ppt.snapshot(pres, out)
    return out


def peek(deck_file):
    """덱을 읽기만 할 때 열 파일. PowerPoint 에 열려 있으면 열린 문서의 지금 상태를 떠낸 것(번호가 화면과 맞는다),
    직접 열 수 없으면(자동 저장으로 열린 OneDrive 덱) 복사본, 아니면 덱 파일 그대로."""
    pres = live_doc(deck_file)
    if pres is not None:
        try:
            return live_copy(pres, deck_file, "peek")
        except Exception:
            pass   # PowerPoint 가 바쁘다: 저장된 파일로 본다
    try:
        with open(deck_file, "rb"):
            return deck_file
    except PermissionError:
        tmp = ri.TMP / "edit" / ("peek_" + hashlib.sha1(str(deck_file).lower().encode("utf-8")).hexdigest()[:10] + deck_file.suffix)
        tmp.parent.mkdir(parents=True, exist_ok=True)
        copy_wait(deck_file, tmp, 10)
        return tmp


def put_back(lib, tmp, deck_file, stamp, seen):
    """확인이 끝난 복사본을 원본에 덮어쓴다. 그 직전에 원본을 백업한다. 반환: 백업 경로"""
    st = deck_file.stat()
    if (st.st_mtime, st.st_size) != seen:
        raise RuntimeError(tr("작업하는 사이에 덱이 바뀌어 덮어쓰지 않았습니다. 다시 스캔한 뒤 해 주세요"))
    bak = backup(lib, deck_file, stamp)
    put_file(tmp, deck_file, seen)
    tmp.unlink(missing_ok=True)
    return bak


def why(e):
    """오류를 사람이 읽을 수 있는 한 줄로."""
    if isinstance(e, PermissionError):
        return tr("다른 프로그램(PowerPoint·OneDrive)이 파일을 사용 중입니다. 잠시 뒤 다시 해 주세요")
    if isinstance(e, RuntimeError):   # 이 프로그램이 까닭을 적어 낸 것은 그대로 보인다
        return str(e)[:300]
    return f"{type(e).__name__}: {e}"[:160]


ZOOM_KEYS = ((b"sldZm", tr("슬라이드 확대")), (b"sectionZm", tr("구역 확대")), (b"summaryZm", tr("요약 확대")))
ZOOM_FIX = tr("다른 덱에서도 쓸 슬라이드라면 [원본 열기]로 Zoom 을 지우고 다시 스캔하세요")


def zoom_in(path):
    """슬라이드 파일(라이브러리의 1장짜리 원본)에 확대/축소(Zoom) 개체가 있으면 그 종류, 없으면 빈 문자열.

    Zoom 은 같은 덱의 다른 슬라이드를 가리키므로, 그 슬라이드가 없는 덱에 넣으면 PowerPoint 가 링크와 미리보기 그림을 끊는다.
    """
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if re.fullmatch(r"ppt/slides/slide\d+\.xml", name):
                    xml = z.read(name)
                    return ", ".join(label for key, label in ZOOM_KEYS if key in xml)
    except (OSError, zipfile.BadZipFile):
        pass
    return ""


def title_of(path, part):
    with zipfile.ZipFile(path) as z:
        return slide_info(z, part)[0]


def current_hashes(db):
    return {sid: (rev, h_full, h_text) for sid, rev, h_full, h_text in db.execute(
        "SELECT s.slide_id, s.current_rev, r.h_full, r.h_text FROM slides s "
        "JOIN revisions r ON r.slide_id = s.slide_id AND r.rev = s.current_rev")}


def retire_current(db, lib, sid):
    """새 Rev 가 들어오기 직전에 지금의 현재본 파일을 _history 로 옮긴다. 현재본은 slides/ 에만 두기 때문이다."""
    rev = db.execute("SELECT current_rev FROM slides WHERE slide_id = ?", (sid,)).fetchone()[0]
    src, keep = lib / "slides" / f"{sid}.pptx", lib / "slides" / "_history" / f"{sid}_r{rev}.pptx"
    if src.exists():
        keep.parent.mkdir(parents=True, exist_ok=True)   # 새 라이브러리에는 slides\_history 가 아직 없다
        move_wait(src, keep)


def add_revision(db, lib, sid, rev, h_full, h_text, source, index, title, note):
    """slides/ID.pptx 에 새 내용이 이미 들어 있을 때 대장에 새 Rev 를 적는다.

    이전 Rev 의 파일은 부르는 쪽이 _history 로 옮겨 둔다 (retire_current, 체크인에서는 keep_previous).
    """
    old = db.execute("SELECT current_rev FROM slides WHERE slide_id = ?", (sid,)).fetchone()[0]
    kept = lib / "slides" / "_history" / f"{sid}_r{old}.pptx"
    db.execute("UPDATE revisions SET file = ? WHERE slide_id = ? AND rev = ?",
               (f"slides/_history/{kept.name}" if kept.exists() else None, sid, old))
    db.execute("INSERT INTO revisions VALUES (?,?,?,?,?,?,?,?,?)",
               (sid, rev, h_full, h_text, datetime.date.today().isoformat(), source, index, f"slides/{sid}.pptx", note))
    db.execute("UPDATE slides SET current_rev = ?, title = ?, text = NULL, size = NULL WHERE slide_id = ?", (rev, title, sid))
    sdb.log(db, "개정", slide_id=sid, deck_path=source, detail=f"Rev {old} → {rev}. {note}")
    db.commit()


def slide_files(lib, sid):
    """슬라이드 하나가 라이브러리에서 차지하는 파일들 (현재본, 썸네일, 이전 Rev)."""
    files = [lib / "slides" / f"{sid}.pptx", lib / "thumbs" / f"{sid}.png", *(lib / "slides" / "_history").glob(f"{sid}_r*.pptx")]
    return [f for f in files if f.exists()]


def library_size(lib):
    """{"라이브러리": 슬라이드·이력·썸네일, "제외": 제외한 슬라이드 보관분, "백업": 덱 백업} 의 크기(MB)."""
    def mb(*folders):
        return sum(p.stat().st_size for d in folders if (lib / d).exists() for p in (lib / d).rglob("*")
                   if p.is_file() and "_wip" not in p.parts) / 1e6
    return {"라이브러리": mb("slides", "thumbs"), "제외": mb("_removed"), "백업": mb("_backup")}


STORAGE_PARTS = (("현재본", "slides", ("_history",)), ("이전 Rev", "slides/_history", ()), ("썸네일", "thumbs", ()),
                 ("덱 백업", "_backup", ()), ("제외 보관", "_removed", ()), ("대장", "_index", ()))


def storage_usage(lib):
    """라이브러리 폴더의 쓰임새: {이름: (바이트, 파일 수)} 와 "전체". 설정의 용량·보관 탭과 '할 일' 줄에 쓴다."""
    out = {}
    for name, folder, skip in STORAGE_PARTS:
        p = lib / folder
        size = n = 0
        for f in p.rglob("*") if p.exists() else []:
            if f.is_file() and not any(s in f.relative_to(p).parts for s in skip) and "_wip" not in f.parts:
                size, n = size + f.stat().st_size, n + 1
        out[name] = (size, n)
    out["전체"] = (sum(s for s, _ in out.values()), sum(n for _, n in out.values()))
    return out


PRUNE_KINDS = ("덱 백업", "제외 보관")   # 지울 수 있는 보관분. 라이브러리의 슬라이드는 ID 단위로만 뺀다 (이전 Rev 파일만 따로 지우지 않는다)
PRUNE_DAYS = {"덱 백업": "keep_backup_days", "제외 보관": "keep_removed_days"}


def prune_candidates(db, lib):
    """지울 수 있는 보관분을 오래된 것부터: [{"kind", "date"(ISO), "size", "files", "what"}]

    덱 백업은 폴더(이름의 날짜), 제외 보관은 슬라이드 ID 단위(제외한 날).
    """
    out = []
    if (lib / "_backup").exists():
        for folder in (lib / "_backup").iterdir():
            m = re.match(r"(\d{4})(\d{2})(\d{2})_", folder.name)
            if folder.is_dir() and m:
                files = [f for f in folder.rglob("*") if f.is_file()]
                out.append({"kind": "덱 백업", "date": f"{m[1]}-{m[2]}-{m[3]}", "size": sum(f.stat().st_size for f in files),
                            "files": len(files), "what": folder})
    when = dict(db.execute("SELECT slide_id, removed_at FROM removed"))
    for sid, _, _, folder, _ in removed_list(db, lib):
        if folder is None:
            continue
        files = [f for d in (lib / "_removed").iterdir() for f in d.glob(f"{sid}*")
                 if f.name in (f"{sid}.json", f"{sid}.pptx", f"{sid}.png") or f.name.startswith(f"{sid}_r")]
        out.append({"kind": "제외 보관", "date": (when.get(sid) or "")[:10], "size": sum(f.stat().st_size for f in files),
                    "files": len(files), "what": sid})
    return sorted(out, key=lambda c: (c["date"], PRUNE_KINDS.index(c["kind"])))


def deck_day(cfg, path, mtime):
    """덱의 날짜 (slidelib_sync.deck_date 와 같은 규칙): 스캔 폴더 아래 상대 경로 앞의 YY_MMDD, 없으면 파일 수정일."""
    import datetime as dt
    if cfg.get("folder_date", True):
        for folder in cfg.get("scan_folders", []):
            try:
                rel = str(Path(path).relative_to(folder))
            except ValueError:
                continue
            m = re.match(r"(\d\d)_(\d\d)(\d\d)", rel)
            if m:
                y, mo, d = (int(x) for x in m.groups())
                try:
                    return dt.date(2000 + y, mo, max(d, 1))
                except ValueError:
                    pass
            break
    return dt.date.fromtimestamp(mtime)


def last_used(cfg, db):
    """{슬라이드 ID: 마지막으로 쓰인 날(ISO)}. 그 ID 의 어느 Rev 든 든 덱 중 가장 최근 덱의 날짜. 어느 덱에도 없으면 등록한 날."""
    out = {sid: (at or "")[:10] for sid, at in db.execute("SELECT slide_id, created_at FROM slides")}
    rows = db.execute("SELECT DISTINCT u.slide_id, d.path, d.mtime FROM usages u JOIN decks d ON d.path = u.deck_path").fetchall()
    for sid, path in db.execute("SELECT DISTINCT slide_id, deck_path FROM unread_usages"):   # 지금 읽지 못한 덱(OneDrive 에만 있음 등)도 쓰고 있는 것이다
        try:
            mtime = Path(path).stat().st_mtime
        except OSError:
            mtime = time.time()   # 언제 것인지 알 수 없으면 최근에 쓴 것으로 본다 (지우지 않는 쪽)
        rows.append((sid, path, mtime))
    for sid, path, mtime in rows:
        day = deck_day(cfg, path, mtime).isoformat()
        if day > out.get(sid, ""):
            out[sid] = day
    return out


def unused_slides(cfg, db, lib, days):
    """마지막으로 쓰인 지 days 일이 지난 슬라이드, 오래된 것부터: [(ID, 마지막 사용일, 바이트)]. days=0 이면 모든 슬라이드를 오래된 순으로."""
    import datetime as dt
    limit = (dt.date.today() - dt.timedelta(days=days)).isoformat() if days else "9999"
    out = [(sid, day, sum(f.stat().st_size for f in slide_files(lib, sid))) for sid, day in last_used(cfg, db).items() if day < limit]
    return sorted(out, key=lambda x: (x[1], x[0]))


def drop_aged(cfg, db, lib, ids, purge_now, days_note=None):
    """오래 안 쓴 슬라이드를 라이브러리에서 뺀다 (reason 'aged': 그 뒤의 새 덱에 나타나면 다시 등록된다). purge_now 면 보관하지 않고 바로 지운다."""
    import contextlib
    import io
    with contextlib.redirect_stdout(io.StringIO()):
        gone = remove(cfg, db, lib, ids, True, "aged", "오래 안 써 제외", days_note)
        if purge_now and gone:   # 파일이 열려 있어 빼지 못한 것은 지우지 않는다
            purge(db, lib, gone)


def media_slides(db, lib):
    """등록된 슬라이드 중 동영상·오디오 파일이 든 것: [(ID, 종류, 바이트(이전 Rev 포함))], 큰 것부터."""
    import zipfile
    from slidelib_sync import AUDIO_EXT, VIDEO_EXT
    out = []
    for (sid,) in db.execute("SELECT slide_id FROM slides"):
        f = lib / "slides" / f"{sid}.pptx"
        if not f.exists():
            continue
        try:
            with zipfile.ZipFile(f) as z:
                exts = {os.path.splitext(n)[1].lower() for n in z.namelist() if n.startswith("ppt/media/")}
        except zipfile.BadZipFile:
            continue
        kind = "동영상" if exts & VIDEO_EXT else "오디오" if exts & AUDIO_EXT else ""
        if kind:
            out.append((sid, kind, sum(x.stat().st_size for x in slide_files(lib, sid))))
    return sorted(out, key=lambda x: -x[2])


KEEP_BACKUP_DAYS = 7   # 이보다 새 덱 백업은 용량 한도를 넘어도 지우지 않는다 (방금 한 교체를 되돌릴 수 있어야 한다)


def prune_storage(cfg, db, lib, apply=True, days=None, by_date=None):
    """보관분(덱 백업·제외 보관·이전 Rev 파일)을 지워 용량을 맞춘다. 현재본·썸네일·대장은 건드리지 않는다.

    1) 기한이 지난 것을 지운다 — 한도를 넘었을 때, 또는 by_date(설정 prune_by_date: 여유가 있어도 지움)일 때.
       라이브러리 보관 기한(keep_unused_days)이 지난 슬라이드(마지막으로 쓰인 날 기준, ID 단위)는 제외 보관으로 옮긴다.
    2) 그래도 한도(max_gb)를 넘으면 보관분(덱 백업·제외 보관)을 종류 가리지 않고 오래된 것부터 한도 아래로 지운다.
       최근 7일(KEEP_BACKUP_DAYS)의 덱 백업은 남긴다.
    3) 그래도 넘으면 오래 안 쓴 슬라이드부터 ID 단위(현재본·이전 Rev·썸네일 함께)로 뺀다 — 설정 auto_drop_unused 일 때만 바로 하고,
       아니면 "unused_needed" 로 알려 화면이 묻는다. 뺀 슬라이드는 그 뒤의 새 덱에 나타나면 다시 등록된다.
    days 를 주면 설정 대신 그 보관 기한을 쓴다. 기한 0 = 그 종류는 기한으로는 지우지 않는다.
    반환: {"by_date": {종류: (개수, 바이트)}, "by_limit": {…}, "before", "after", "limit", "still_over", "unused_needed": [(ID, 마지막 사용일, 바이트)]}
    """
    import datetime as dt
    d = days or {}
    today = dt.date.today()
    limit = float(cfg.get("max_gb") or 0) * 1e9
    before = storage_usage(lib)["전체"][0]
    over = bool(limit) and before > limit
    if by_date is None:
        by_date = bool(cfg.get("prune_by_date")) or over
    aged = []
    n = int(d.get("keep_unused_days", cfg.get("keep_unused_days", 0)) or 0)
    if by_date and n:   # 라이브러리 보관 기한: 제외 보관으로 옮긴다 (용량은 그대로이고, 아래 ②③이나 제외 보관 기한이 지운다)
        aged = unused_slides(cfg, db, lib, n)
        if aged and apply:
            drop_aged(cfg, db, lib, [sid for sid, _, _ in aged], False, {sid: tr("마지막 사용 {day}").format(day=day) for sid, day, _ in aged})
    cands = prune_candidates(db, lib)
    picked = {}   # id(cand) → 까닭
    if by_date:
        for c in cands:
            n = int(d.get(PRUNE_DAYS[c["kind"]], cfg.get(PRUNE_DAYS[c["kind"]], 0)) or 0)
            try:
                age = (today - dt.date.fromisoformat(c["date"])).days if c["date"] else None
            except ValueError:
                age = None
            if n and age is not None and age > n:
                picked[id(c)] = "by_date"
    remaining = before - sum(c["size"] for c in cands if id(c) in picked)
    if limit and remaining > limit:
        for c in cands:   # 오래된 것부터
            if remaining <= limit:
                break
            if c["kind"] == "덱 백업" and c["date"] > (today - dt.timedelta(days=KEEP_BACKUP_DAYS)).isoformat():
                continue
            if id(c) not in picked:
                picked[id(c)] = "by_limit"
                remaining -= c["size"]
    out = {"by_date": {k: [0, 0] for k in PRUNE_KINDS + ("오래 안 쓴 슬라이드",)}, "by_limit": {k: [0, 0] for k in PRUNE_KINDS + ("오래 안 쓴 슬라이드",)},
           "before": before, "after": remaining, "limit": limit, "still_over": bool(limit) and remaining > limit, "unused_needed": []}
    out["by_date"]["오래 안 쓴 슬라이드"] = [len(aged), 0]   # 제외 보관으로 옮긴 것: 용량은 줄지 않는다
    for c in cands:
        why = picked.get(id(c))
        if why:
            out[why][c["kind"]][0] += 1
            out[why][c["kind"]][1] += c["size"]
    if out["still_over"]:   # ③ 보관분을 다 지워도 넘는다: 오래 안 쓴 슬라이드부터 (제외 보관을 거치지 않고 바로 지운다)
        # 위에서 남긴 최근 덱 백업의 용량까지 슬라이드를 빼서 채우지는 않는다 (며칠 뒤 저절로 풀린다)
        recent = sum(c["size"] for c in cands if id(c) not in picked and c["kind"] == "덱 백업")
        need, pick = remaining - limit - recent, []
        aged_ids = {sid for sid, _, _ in aged}
        for sid, day, size in unused_slides(cfg, db, lib, 0):
            if need <= 0:
                break
            if sid in aged_ids:
                continue   # 방금 제외 보관으로 옮긴 것은 위 ②의 후보에 이미 들어 있다 (removed_at 이 오늘이라 맨 뒤)
            pick.append((sid, day, size))
            need -= size
        if pick and cfg.get("auto_drop_unused") and apply:
            drop_aged(cfg, db, lib, [sid for sid, _, _ in pick], True, {sid: tr("마지막 사용 {day} · 한도 맞춤").format(day=day) for sid, day, _ in pick})
            out["by_limit"]["오래 안 쓴 슬라이드"] = [len(pick), sum(s for _, _, s in pick)]
            remaining -= sum(s for _, _, s in pick)
            out["after"], out["still_over"] = remaining, remaining > limit
        else:
            out["unused_needed"] = pick
    if apply and (picked or aged or out["by_limit"]["오래 안 쓴 슬라이드"][0]):
        for c in cands:
            if id(c) not in picked:
                continue
            if c["kind"] == "덱 백업":
                shutil.rmtree(c["what"], ignore_errors=True)
        ids = [c["what"] for c in cands if id(c) in picked and c["kind"] == "제외 보관"]
        if ids:
            purge(db, lib, ids)   # 제외한 사실과 내용은 계속 기억한다 (번호 재사용·재등록 방지)
        text = " / ".join(f"{tr('기한 지남') if why == 'by_date' else tr('한도 맞춤')}: " + ", ".join(tr("{k} {0}개 {1:.0f}MB").format(v[0], v[1] / 1e6, k=tr(k)) for k, v in out[why].items() if v[0])
                          for why in ("by_date", "by_limit") if any(v[0] for v in out[why].values()))
        sdb.log(db, "보관 정리", detail=text + f" → {remaining / 1e9:.2f}GB" + (tr(" (한도 {0:g}GB)").format(limit / 1e9) if limit else ""))
        db.commit()
    for why in ("by_date", "by_limit"):
        out[why] = {k: tuple(v) for k, v in out[why].items()}
    return out


def prune_text(r):
    """prune_storage 의 결과를 한 줄로."""
    parts = []
    for why, label in (("by_date", tr("기한 지남")), ("by_limit", tr("한도 맞춤"))):
        items = [tr("{k} {n}개").format(k=tr(k), n=n) + (f"({v / 1e6:.0f}MB)" if v else tr(" → 제외 보관")) for k, (n, v) in r[why].items() if n]
        if items:
            parts.append(f"{label}: " + ", ".join(items))
    return " / ".join(parts)


def dedupe_current(db, lib, apply):
    """예전 방식으로 _history 에 한 벌 더 있던 현재 Rev 의 사본을 지운다. 반환: (개수, 바이트)

    slides/ 의 현재본이 대장에 적힌 내용과 같을 때만 지운다 (직접 고쳐서 아직 체크인하지 않은 것은 사본이 유일한 원래 내용이다).
    """
    n = size = 0
    for sid, (rev, h_full, h_text) in current_hashes(db).items():
        dup, main = lib / "slides" / "_history" / f"{sid}_r{rev}.pptx", lib / "slides" / f"{sid}.pptx"
        if not dup.exists() or not main.exists():
            continue
        s = scan_deck(main)["slides"]
        if len(s) == 1 and (s[0]["h_full"], s[0]["h_text"]) == (h_full, h_text):
            n, size = n + 1, size + dup.stat().st_size
            if apply:
                dup.unlink()
    return n, size


def purge(db, lib, ids):
    """제외한 슬라이드의 보관 파일을 완전히 지운다 (되살릴 수 없다). 반환: 비운 바이트

    제외한 사실과 내용은 계속 기억하므로 ID 번호를 다시 쓰지 않고, 스캔 때 다시 등록하지도 않는다.
    """
    ids = [i for i in ids if not db.execute("SELECT 1 FROM slides WHERE slide_id = ?", (i,)).fetchone()]   # 파일이 열려 있어 빼지 못한 것은 건드리지 않는다
    freed = 0
    for folder in list((lib / "_removed").iterdir()) if (lib / "_removed").exists() else []:
        for f in list(folder.iterdir()):
            sid = next((i for i in ids if f.name in (f"{i}.json", f"{i}.pptx", f"{i}.png") or f.name.startswith(f"{i}_r")), None)
            if sid:
                freed += f.stat().st_size
                f.unlink()
        drop_if_empty(folder)
    for sid in ids:
        sdb.log(db, "완전 삭제", slide_id=sid)
    db.commit()
    return freed


# CONTENT_HASH 태그에 해시 대신 적어 두는 값. 슬라이드 크기가 다른 덱에 넣어 배치가 다시 계산됐고, 그 덱에서의 해시는
# 저장된 뒤에야 알 수 있어 아직 적지 못했다는 뜻이다. 스캔은 글·그림이 같으면 고친 것으로 보지 않고, 태그를 적을 때 해시를 채운다
HASH_PENDING = "PENDING"


def tags_for(cfg, sid, rev, h_full, h_text):
    return {"SLIDE_ID": sid, "REV": str(rev), "LIB_ID": cfg["lib_id"], "CONTENT_HASH": h_full, "TEXT_HASH": h_text}


# ---------- status ----------

def status(cfg, db, lib):
    skipped = sdb.rescan_usages(db, cfg)
    export_or_tell(db, lib)
    print(tr("라이브러리 {0}건, 덱 {1}개 스캔").format(db.execute('SELECT COUNT(*) FROM slides').fetchone()[0], db.execute('SELECT COUNT(*) FROM decks').fetchone()[0]) + (tr(", 건너뜀 {skipped}").format(skipped=skipped) if skipped else ""))
    changed = changed_library(db, lib)
    if changed:
        print(tr("\n[라이브러리에서 고쳤지만 아직 체크인하지 않은 것] {0}건 → checkin").format(len(changed)))
        for sid, rev, _, _, problem in changed:
            print(tr("   {sid}  현재 Rev {rev}").format(sid=sid, rev=rev) + (f"  ({problem})" if problem else ""))
    rows = db.execute("""SELECT u.state, u.deck_path, u.slide_index, u.slide_id, u.rev, s.current_rev, s.title, d.updatable
                         FROM usages u JOIN slides s ON s.slide_id = u.slide_id JOIN decks d ON d.path = u.deck_path
                         WHERE u.state != '최신' ORDER BY d.updatable DESC, u.deck_path, u.slide_index""").fetchall()
    target = [r for r in rows if r[7]]
    print(tr("\n[교체 대상 덱] 구버전 {0}장, 덱에서 고친 것(로컬수정) {1}장").format(sum(r[0] == '구버전' for r in target), sum(r[0] == '로컬수정' for r in target)))
    for st, deck, idx, sid, rev, cur, title, _ in target:
        print(tr("   {st:<5} {0} #{idx}  {sid} r{rev} (최신 r{cur})  {1}").format(sdb.short(cfg, deck), title[:30], st=sdb.state_label(st), idx=idx, sid=sid, rev=rev, cur=cur))
    other = [r for r in rows if not r[7]]
    print(tr("[교체 제외 덱] 구버전 {0}장 (덱 {1}개). 상세는 사용처.xlsx").format(len(other), len({r[1] for r in other})))


# ---------- checkin: 라이브러리 파일을 고친 경우 ----------

def rev_hashes(db):
    """{(ID, Rev): {(전체 해시, 텍스트 해시), …}}  Rev 하나가 가질 수 있는 해시들.

    보통은 하나지만, PowerPoint 가 저장하면서 내용을 조금 바꾸는 슬라이드(깨진 그림을 버리는 경우 등)는
    덱에 있을 때의 해시와 다시 저장한 뒤의 해시가 달라서 별칭(rev_alias)을 함께 가진다.
    """
    out = collections.defaultdict(set)
    for sid, rev, h_full, h_text in db.execute(
            "SELECT slide_id, rev, h_full, h_text FROM revisions UNION SELECT slide_id, rev, h_full, h_text FROM rev_alias"):
        out[(sid, rev)].add((h_full, h_text))
    return out


def changed_library(db, lib):
    """[(ID, 현재 Rev, 파일, 스캔 결과, 문제)]: 라이브러리 파일 내용이 대장의 현재 Rev 와 다른 것."""
    out = []
    known = rev_hashes(db)
    cache = {r[0]: r[1:] for r in db.execute("SELECT slide_id, mtime, size, h_full, h_text FROM lib_cache")}
    for sid, (rev, h_full, h_text) in sorted(current_hashes(db).items()):
        path = lib / "slides" / f"{sid}.pptx"
        if not path.exists():
            out.append((sid, rev, path, None, tr("라이브러리 파일이 없음")))
            continue
        st = path.stat()
        c = cache.get(sid)
        if c and (c[0], c[1]) == (st.st_mtime, st.st_size):   # 파일이 그대로면 지난번에 읽은 해시를 쓴다
            got = (c[2], c[3])
        else:
            try:
                s = scan_deck(path)["slides"]
            except Exception as e:   # 깨졌거나 잠긴 파일 하나 때문에 프로그램이 켜지지 않으면 안 된다. 현황 탭에 문제로 알린다
                out.append((sid, rev, path, None, tr("파일을 읽을 수 없음 ({0})").format(type(e).__name__)))
                continue
            if len(s) != 1:
                out.append((sid, rev, path, None, tr("슬라이드가 {0}장: 1장이어야 함").format(len(s))))
                continue
            got = (s[0]["h_full"], s[0]["h_text"])
            db.execute("INSERT OR REPLACE INTO lib_cache VALUES (?,?,?,?,?)", (sid, st.st_mtime, st.st_size, *got))
        if got not in known[(sid, rev)]:
            out.append((sid, rev, path, {"h_full": got[0], "h_text": got[1]}, None))
    db.commit()
    return out


def keep_previous(app, cfg, db, lib, sid, rev):
    """라이브러리 파일이 이미 고쳐진 뒤라 현재 Rev 의 보관본이 없으면, 그 Rev 가 그대로 들어 있는 덱에서 뽑아 보관한다."""
    keep = lib / "slides" / "_history" / f"{sid}_r{rev}.pptx"
    if keep.exists():
        return True
    h_text = current_hashes(db)[sid][2]
    for deck, index in db.execute("SELECT deck_path, slide_index FROM usages WHERE slide_id = ? AND rev = ? AND h_text = ?", (sid, rev, h_text)):
        ri.TMP.mkdir(parents=True, exist_ok=True)
        work = ri.TMP / "keep_src.pptx"
        shutil.copy2(sdb.deck_abs(cfg, deck), work)   # 덱 원본은 열지 않는다
        ri.extract_slide(app, work, index, keep, tags=tags_for(cfg, sid, rev, *current_hashes(db)[sid][1:]))
        if ri.scan_retry(keep)["slides"][0]["h_text"] == h_text:
            return True
        keep.unlink(missing_ok=True)
    return False


def checkin(cfg, db, lib, ids, note, apply, refresh=True, force=()):
    """라이브러리 원본 파일을 직접 고친 것을 새 Rev 로 올린다. 반환: 올린 건수

    force: 내용 해시가 그대로여도 새 Rev 로 올릴 ID (글꼴·색처럼 해시에 잡히지 않는 서식만 고친 경우, 사용자가 직접 지정).
    """
    if apply:
        require_ready(db, lib)   # 되돌리지 못한 파일을 '직접 고친 것'으로 잘못 보고 올리지 않게
    changed = [c for c in changed_library(db, lib) if not ids or c[0] in ids]
    for sid in force:
        path = lib / "slides" / f"{sid}.pptx"
        if sid in current_hashes(db) and sid not in {c[0] for c in changed} and path.exists():
            s = scan_deck(path)["slides"][0]
            changed.append((sid, current_hashes(db)[sid][0], path, {"h_full": s["h_full"], "h_text": s["h_text"]}, None))
    if not changed:
        print(tr("체크인할 변경이 없습니다."))
        return 0
    for sid, rev, path, s, problem in changed:
        print(f"  {sid}  Rev {rev} → {rev + 1}" + (tr("   건너뜀: {problem}").format(problem=problem) if problem else ""))
    if not apply:
        print(tr("\n--apply 를 붙이면 위 내용대로 체크인합니다."))
        return 0
    app, was_running = ri.start_app()
    done = 0
    try:
        for sid, rev, path, s, problem in changed:
            if problem:
                continue
            if is_open(path):
                print(tr("  {sid}: PowerPoint 에서 열려 있어 건너뜀").format(sid=sid))
                continue
            app = ri.live_app(app)
            if not keep_previous(app, cfg, db, lib, sid, rev):
                print(tr("  {sid}: 이전 Rev {rev} 의 파일을 찾지 못해 이력 파일 없이 진행합니다").format(sid=sid, rev=rev))
            thumb, kept = lib / "thumbs" / f"{sid}.png", lib / "thumbs" / "_history" / f"{sid}_r{rev}.png"
            if thumb.exists() and not kept.exists():   # 곧 이전 Rev 가 될 지금의 그림을 남겨 둔다 (비교용)
                kept.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(thumb, kept)
            pres = app.Presentations.Open(str(path), 0, 0, 0)
            try:
                for k, v in tags_for(cfg, sid, rev + 1, s["h_full"], s["h_text"]).items():
                    pres.Slides(1).Tags.Add(k, v)
                pres.Slides(1).Export(str(lib / "thumbs" / f"{sid}.png"), "PNG", 640, 360)
                pres.Save()
            finally:
                pres.Close()
            got = ri.scan_retry(path)["slides"][0]
            if (got["h_full"], got["h_text"]) != (s["h_full"], s["h_text"]):
                print(tr("  {sid}: 저장 후 내용이 달라져 중단 (대장은 바꾸지 않음)").format(sid=sid))
                continue
            add_revision(db, lib, sid, rev + 1, s["h_full"], s["h_text"], "라이브러리", 1, title_of(path, got["part"]), note)
            done += 1
    finally:
        ri.stop_app(app, was_running)
    print(tr("\n체크인 {done}건 완료").format(done=done))
    if refresh:
        status(cfg, db, lib)
    return done


# ---------- promote: 덱 안에서 고친 경우 ----------

def find_deck(cfg, db, text):
    hits = [r[0] for r in db.execute("SELECT path FROM decks") if text in r[0]]
    if len(hits) != 1:
        raise SystemExit(tr("'{text}' 에 해당하는 덱이 {0}개입니다: {1}").format(len(hits), hits[:5], text=text))
    return hits[0], sdb.deck_abs(cfg, hits[0])


def promote(cfg, db, lib, deck_text, note, apply):
    if apply:
        require_ready(db, lib)
    sdb.rescan_usages(db, cfg)
    rel, deck_file = find_deck(cfg, db, deck_text)
    cur = current_hashes(db)
    lib_changed = {c[0] for c in changed_library(db, lib)}
    seen, jobs = set(), []
    for s in scan_deck(deck_file)["slides"]:
        sid, t = s["tags"].get("SLIDE_ID"), s["tags"]
        if sid not in cur or (t.get("CONTENT_HASH"), t.get("TEXT_HASH")) == (s["h_full"], s["h_text"]) \
                or (t.get("CONTENT_HASH") == HASH_PENDING and t.get("TEXT_HASH") == s["h_text"]):
            continue
        rev = cur[sid][0]
        problem = None
        if int(t.get("REV", 0)) != rev:
            problem = tr("덱의 슬라이드가 구버전(r{0}) 기준이라 최신 r{rev} 와 충돌").format(t.get('REV'), rev=rev)
        elif sid in lib_changed:
            problem = tr("라이브러리 파일도 고쳐진 상태(체크인 전)라 충돌")
        elif sid in seen:
            problem = tr("같은 ID 가 이 덱에 여러 장: 첫 장만 반영")
        seen.add(sid)
        jobs.append((s, sid, rev, problem))
        print(f"  #{s['index']:<3} {sid}  Rev {rev} → {rev + 1}" + (tr("   건너뜀: {problem}").format(problem=problem) if problem else ""))
    jobs = [j for j in jobs if not j[3]]
    if not jobs:
        print(tr("새 Rev 로 올릴 변경이 없습니다."))
        return
    if not apply:
        print(tr("\n--apply 를 붙이면 위 슬라이드를 새 Rev 로 올립니다 (덱에는 태그만 갱신)."))
        return
    if is_open(deck_file):
        raise SystemExit(tr("덱이 PowerPoint 에서 열려 있습니다. 닫고 다시 실행해 주세요."))
    stamp = time.strftime("%Y%m%d_%H%M%S")
    bak = backup(lib, deck_file, stamp)
    before = scan_deck(deck_file)["slides"]
    tag_plan = {s["index"]: tags_for(cfg, sid, rev + 1, s["h_full"], s["h_text"]) for s, sid, rev, _ in jobs}
    app, was_running = ri.start_app()
    try:
        try:
            ri.write_tags(app, deck_file, tag_plan)
            err = ri.verify_tagged(deck_file, before, tag_plan)
        except Exception as e:
            err = why(e)
        if err:
            put_file(bak, deck_file)
            raise SystemExit(tr("덱 검증 실패 ({err}). 백업으로 되돌렸습니다.").format(err=err))
        ri.TMP.mkdir(parents=True, exist_ok=True)
        work = ri.TMP / "promote_src.pptx"
        shutil.copy2(deck_file, work)
        for s, sid, rev, _ in jobs:
            out = lib / "slides" / f"{sid}.pptx"
            app = ri.live_app(app)
            retire_current(db, lib, sid)   # 지금의 현재본은 이력으로 옮기고 그 자리에 새 Rev 를 뽑는다
            ri.extract_slide(app, work, s["index"], out, thumb=lib / "thumbs" / f"{sid}.png")
            got = ri.scan_retry(out)["slides"][0]
            add_revision(db, lib, sid, rev + 1, got["h_full"], got["h_text"], rel, s["index"], title_of(out, got["part"]), note)
    finally:
        ri.stop_app(app, was_running)
    print(tr("\n새 Rev {0}건 등록 (덱 백업: {bak})").format(len(jobs), bak=bak))
    status(cfg, db, lib)


# ---------- update: 일괄 최신화 ----------

def internal_links(path):
    """{링크 대상 슬라이드 번호: [링크가 있는 슬라이드 번호]}"""
    out = {}
    with zipfile.ZipFile(path) as z:
        order = [s["part"] for s in scan_deck(path)["slides"]]
        for i, part in enumerate(order, start=1):
            folder, name = posixpath.split(part)
            rels_part = posixpath.join(folder, "_rels", name + ".rels")
            if rels_part not in z.namelist():
                continue
            for target in _rels(z, part).values():
                if target in order and target != part:
                    out.setdefault(order.index(target) + 1, []).append(i)
    return out


def get_notes(slide):
    try:
        return slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
    except Exception:
        return None


def replace_slides(app, deck_file, jobs):
    """jobs: [(슬라이드 번호, 라이브러리 파일)]. 같은 위치에 새 슬라이드를 넣고 옛 슬라이드를 지운다."""
    pres = app.Presentations.Open(str(deck_file), 0, 0, 0)
    try:
        for index, lib_file in sorted(jobs, reverse=True):
            swap_slide(pres, pres.Slides(index), lib_file)
        pres.Save()
    finally:
        pres.Close()


def swap_slide(pres, old, lib_file):
    """old 의 자리에 라이브러리 파일의 장을 넣고 old 를 지운다. 반환: 새로 들어간 장"""
    index = old.SlideIndex
    hidden, effect, notes = old.SlideShowTransition.Hidden, old.SlideShowTransition.EntryEffect, get_notes(old)
    pres.Slides.InsertFromFile(str(lib_file), index, 1, 1)
    new = pres.Slides(index + 1)
    # 숨김·전환·발표자 노트는 덱마다의 것이므로 옛 슬라이드 것을 이어받는다
    new.SlideShowTransition.Hidden = hidden
    new.SlideShowTransition.EntryEffect = effect
    if notes is not None and notes != get_notes(new):   # 같으면 건드리지 않는다 (빈 노트 페이지를 새로 만들지 않도록)
        try:
            new.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = notes
        except Exception:
            pass
    old.Delete()
    return new


def replace_live(pres, jobs, tags=None):
    """PowerPoint 에 열려 있는 문서에서 바꾼다. jobs: [(장의 고유 번호, 라이브러리 파일)], tags: {고유 번호: 새 장에 더 적을 태그}.

    장은 고유 번호로 찾는다 (하나라도 없으면 아무것도 바꾸지 않고 오류). 앞뒤로 실행 취소 묶음을 끊어 Ctrl+Z 한 번에 통째로 되돌아가게 하고,
    사용자가 보던 자리로 화면을 돌려놓는다. 저장은 PowerPoint 가 한다 (자동 저장, 또는 사용자가 저장할 때).
    """
    if pres.ReadOnly:
        raise RuntimeError(tr("읽기 전용으로 열려 있습니다"))
    try:
        olds = sorted(((pres.Slides.FindBySlideID(uid), uid, f) for uid, f in jobs), key=lambda x: -x[0].SlideIndex)
    except Exception:
        raise RuntimeError(tr("그 사이에 덱이 바뀌었습니다. [다시 스캔] 후 다시 해 주세요"))
    app = pres.Application
    try:
        window = pres.Windows(1)
        seeing = window.View.Slide.SlideIndex
    except Exception:
        window = seeing = None   # 창이 없거나 슬라이드 쇼·여러 슬라이드 보기 중
    app.StartNewUndoEntry()
    try:
        for old, uid, lib_file in olds:   # 뒤에서부터 (번호는 그대로지만 화면이 덜 움직인다)
            new = swap_slide(pres, old, lib_file)
            for k, v in ((tags or {}).get(uid) or {}).items():
                new.Tags.Add(k, v)
    finally:
        app.StartNewUndoEntry()
        if seeing:
            try:
                window.View.GotoSlide(min(seeing, pres.Slides.Count))
            except Exception:
                pass


USAGE_ROWS = """SELECT u.deck_path, u.slide_index, u.slide_id, u.rev, s.current_rev, u.state, s.title, d.updatable, u.h_text, u.h_full
                FROM usages u JOIN slides s ON s.slide_id = u.slide_id JOIN decks d ON d.path = u.deck_path"""


def update(cfg, db, lib, deck_text, ids, include_modified, apply):
    sdb.rescan_usages(db, cfg)
    states = ("구버전", "로컬수정") if include_modified else ("구버전",)
    rows = db.execute(f"{USAGE_ROWS} WHERE u.state IN ({','.join('?' * len(states))}) ORDER BY u.deck_path, u.slide_index",
                      states).fetchall()
    # 덱을 지정하지 않으면 교체 대상 폴더의 덱만. 교체 제외 덱은 --deck 으로 직접 지정했을 때만 건드린다
    rows = [r for r in rows if (deck_text in r[0] if deck_text else r[7]) and (not ids or r[2] in ids)]
    if not rows:
        print(tr("교체할 구버전 슬라이드가 없습니다."))
        return
    replace_rows(cfg, db, lib, rows, apply)


def update_selected(cfg, db, lib, targets, apply, rev=None):
    """화면에서 고른 (덱 경로, 슬라이드 번호)만 교체한다. 교체 대상 폴더 밖의 덱이어도 직접 골랐으므로 교체한다.

    rev: 최신이 아니라 이 Rev 로 바꾼다 (사용자가 고른 옛 Rev). 이때는 덱의 장이 최신이어도 바꾼다.
    """
    rows = []
    for deck, index in targets:
        r = db.execute(f"{USAGE_ROWS} WHERE u.deck_path = ? AND u.slide_index = ?" + ("" if rev else " AND u.state != '최신'"),
                       (deck, index)).fetchone()
        if r:
            rows.append(r)
    if not rows:
        print(tr("교체할 슬라이드가 없습니다 (고른 것이 이미 최신입니다)."))
        return
    replace_rows(cfg, db, lib, sorted(rows, key=lambda r: (r[0], r[1])), apply, rev)


def rev_file(lib, sid, rev, current):
    """그 Rev 의 라이브러리 파일. 현재 Rev 는 slides/ 에, 이전 Rev 는 _history 에 있다."""
    return lib / "slides" / f"{sid}.pptx" if rev == current else lib / "slides" / "_history" / f"{sid}_r{rev}.pptx"


def replace_rows(cfg, db, lib, rows, apply, rev=None):
    """rows(USAGE_ROWS 의 결과)를 덱별로 묶어 미리 보여 주고, apply 면 백업 후 교체한다.

    rev 를 주면 최신 대신 그 Rev 의 파일(_history)로 바꾼다. 바꾼 장은 그 뒤 '구버전 r{rev}→최신'으로 보인다.
    """
    by_deck = {}
    for r in rows:
        by_deck.setdefault(r[0], []).append(r)
    lib_changed = {c[0] for c in changed_library(db, lib)} if rev is None else set()   # 옛 Rev 파일은 체크인과 무관하다
    missing = set()   # 그 Rev 의 파일이 보관되어 있지 않은 슬라이드
    for deck, items in by_deck.items():
        try:
            links = internal_links(peek(sdb.deck_abs(cfg, deck)))   # 열려 있는 덱은 열린 문서의 지금 상태로 본다
        except OSError:
            links = {}   # 지금은 읽을 수 없다 (다른 곳에서 열림 등). 실행할 때 건너뛰며 알린다
        print(f"\n{sdb.short(cfg, deck)}" + ("" if items[0][7] else tr("   (교체 대상 폴더 밖의 덱)")))
        if live_doc(sdb.deck_abs(cfg, deck)) is not None:
            print(tr("   ※ PowerPoint 에 열려 있는 덱 — 닫지 않고 열린 문서에서 바꿉니다. 저장은 PowerPoint 가 하고, 되돌리기는 PowerPoint 의 Ctrl+Z 입니다"))
        for _, idx, sid, old, cur, state, title, *_ in items:
            to = rev or cur
            src = rev_file(lib, sid, to, cur)
            warn = ""
            if rev and rev == old and state in ("최신", "구버전"):
                warn += tr("  ※ 이미 r{rev} 입니다 (같은 내용으로 다시 넣습니다)").format(rev=rev)
            if state == "로컬수정" or (rev and state == "충돌"):
                warn += tr("  ※ 덱에서 고친 내용이 사라집니다")
            if rev and state == "최신":
                warn += tr("  ※ 최신 r{cur} 을 옛 r{rev} 로 되돌립니다. 그 뒤 이 장은 '구버전'으로 보입니다").format(cur=cur, rev=rev)
            if idx in links:
                warn += tr("  ※ {0}번 슬라이드의 링크가 끊어질 수 있습니다").format(links[idx])
            if sid in lib_changed:
                warn += tr("  ※ 라이브러리 파일이 체크인 전 상태")
            if not src.exists():
                warn += tr("  ※ r{to} 의 파일이 보관되어 있지 않아 바꿀 수 없습니다").format(to=to)
                missing.add(sid)
            elif zoom_in(src):
                warn += tr("  ※ 확대/축소(Zoom) 포함: Zoom 이 가리키는 슬라이드가 이 덱에 없으면 PowerPoint 가 끊어 교체되지 않습니다")
            print(f"   #{idx:<3} {sid}  r{old} → r{to}  {sdb.shown_title(title)[:36]}{warn}")
    if not apply:
        if all(r[2] in missing for r in rows):
            print(tr("\n바꿀 수 있는 슬라이드가 없습니다."))
        else:
            print(tr("\n덱 {0}개, 슬라이드 {1}장. --apply 를 붙이면 백업 후 교체합니다.").format(len(by_deck), len(rows)))
        return

    cur = current_hashes(db)
    known = rev_hashes(db)
    stamp = time.strftime("%Y%m%d_%H%M%S")
    opened = open_in_powerpoint()   # 사용자가 PowerPoint 에 연 덱 (자동 저장으로 열어 잠금 파일이 없는 것 포함)
    app, was_running = ri.start_app()
    done = 0
    try:
        for deck, items in by_deck.items():
            deck_file = sdb.deck_abs(cfg, deck)
            items = [r for r in items if r[2] not in lib_changed and r[2] not in missing]
            app = ri.live_app(app)
            pres = live_doc(deck_file, app)   # 이 PC 의 PowerPoint 에 열려 있는 덱은 닫지 않고 열린 문서에서 바꾼다
            if pres is None and is_open(deck_file, opened):
                print(tr("\n{0}: 다른 곳에서 열려 있거나 PowerPoint 가 응답하지 않아 건너뜀").format(sdb.short(cfg, deck)))
                continue
            if not items:
                continue
            touched = False   # 열린 문서를 바꾸기 시작했는가 (그 뒤의 실패는 '덱은 그대로'가 아니다)
            try:
                # 임시 복사본에서 바꾸고 확인한 뒤 원본에 덮어쓴다. 실패하면 원본은 그대로다.
                # 열린 덱은 열린 문서의 지금 상태를 떠낸 것에서 먼저 해 보고, 확인이 끝나면 열린 문서에 같은 일을 한다
                if pres is not None:
                    snap = live_copy(pres, deck_file, "snap")   # 바꾸기 전의 상태. 백업으로 둔다
                    tmp, seen = snap.with_name("edit_" + snap.name.split("_", 1)[1]), None
                    shutil.copy2(snap, tmp)
                else:
                    tmp, seen = working_copy(deck_file)
                before = scan_deck(tmp)["slides"]
                # 마지막 스캔 뒤에 덱이 바뀌었으면 번호가 어긋났을 수 있다. 엉뚱한 슬라이드를 바꾸지 않도록 건너뛴다.
                # 글은 그대로이고 배치·서식만 고친 것도 바뀐 것이다 (그냥 바꾸면 고친 것이 사라진다는 말 없이 사라진다)
                if any(r[1] > len(before) or (before[r[1] - 1]["h_text"], before[r[1] - 1]["h_full"]) != (r[8], r[9]) for r in items):
                    print(tr("\n{0}: 마지막 스캔 뒤에 덱이 바뀌어 건너뜀. [다시 스캔] 후 다시 해 주세요").format(sdb.short(cfg, deck)))
                    continue
                to = {r[2]: rev or cur[r[2]][0] for r in items}   # 슬라이드 → 넣을 Rev
                jobs = [(r[1], rev_file(lib, r[2], to[r[2]], cur[r[2]][0])) for r in items]
                want = {r[1]: r[2] for r in items}
                app = ri.live_app(app)
                replace_slides(app, tmp, jobs)
                after = scan_deck(tmp)["slides"]
                err = None
                if len(after) != len(before):
                    err = tr("슬라이드 수가 달라짐: {0} → {1}").format(len(before), len(after))
                for b, a in zip(before, after):
                    if err:
                        break
                    sid = want.get(a["index"])
                    if sid is None:
                        if (a["h_full"], a["tags"]) != (b["h_full"], b["tags"]):
                            err = tr("{0}번: 교체 대상이 아닌 슬라이드가 달라짐").format(a['index'])
                    elif (a["tags"].get("SLIDE_ID") != sid or a["tags"].get("REV") != str(to[sid])
                          or a["h_text"] not in {t for _, t in known[(sid, to[sid])]}):
                        err = tr("{0}번: 교체 결과가 라이브러리의 r{1} 과 다름").format(a['index'], to[sid])
                        if zoom_in(rev_file(lib, sid, to[sid], cur[sid][0])):   # 흔한 까닭: Zoom 이 가리키는 슬라이드가 이 덱에 없어 PowerPoint 가 끊었다
                            err = (tr("{0}번: {sid} 에는 다른 슬라이드로 가는 확대/축소(Zoom)가 있는데, 이 덱에는 그 슬라이드가 없어 PowerPoint 가 Zoom 링크와 그림을 끊습니다. {ZOOM_FIX}").format(a['index'], sid=sid, ZOOM_FIX=ZOOM_FIX))
                if err:
                    raise RuntimeError(err)
                # 덱의 슬라이드 크기가 달라 배치가 재계산됐으면, 이 덱에서의 실제 해시를 태그에 다시 적는다
                fix = {a["index"]: {"CONTENT_HASH": a["h_full"], "TEXT_HASH": a["h_text"]}
                       for a in after if a["index"] in want and a["tags"].get("CONTENT_HASH") != a["h_full"]}
                if fix:
                    ri.write_tags(app, tmp, fix)
                if pres is None:
                    bak = put_back(lib, tmp, deck_file, stamp, seen)
                else:
                    import slidelib_sync   # 서로 불러 쓰는 모듈이라 여기서 가져온다
                    uid = dict(enumerate(slidelib_sync.slide_uids(snap), start=1))   # 번호 → 장의 고유 번호 (그 사이 장을 옮겼어도 맞는 장을 찾는다)
                    expect = scan_deck(tmp)["slides"] if fix else after
                    bak = backup(lib, deck_file, stamp, snap)
                    touched = True
                    replace_live(pres, [(uid[i], f) for i, f in jobs], {uid[i]: t for i, t in fix.items()})
                    check = live_copy(pres, deck_file, "check")   # 열린 문서의 결과가 미리 해 본 것과 같은지 본다
                    got = scan_deck(check)["slides"]
                    if [(a["h_full"], a["tags"]) for a in got] != [(a["h_full"], a["tags"]) for a in expect]:
                        raise RuntimeError(tr("열린 문서의 결과가 미리 확인한 것과 다릅니다"))
                    for f in (snap, tmp, check):
                        f.unlink(missing_ok=True)
            except Exception as e:
                if touched:
                    print(tr("\n{0}: 바꾸지 못했습니다. PowerPoint 에서 Ctrl+Z 로 되돌려 주세요 ({1}). 바꾸기 전 상태의 백업: {bak}").format(sdb.short(cfg, deck), why(e), bak=bak))
                else:
                    print(tr("\n{0}: 바꾸지 못했습니다. 덱은 그대로입니다 ({1})").format(sdb.short(cfg, deck), why(e)))
                continue
            where = tr("PowerPoint 에 열린 문서에서 교체 (저장은 PowerPoint 가), ") if pres is not None else ""
            for _, idx, sid, old, c, state, *_ in items:
                sdb.log(db, "교체", slide_id=sid, deck_path=deck,
                        detail=f"#{idx} r{old} → r{to[sid]} ({state})" + (tr(", 사용자가 고른 옛 Rev (최신 r{c})").format(c=c) if to[sid] != c else "") + tr(", {where}백업 {bak}").format(where=where, bak=bak))
            db.commit()
            done += len(items)
            if pres is not None:
                print(tr("\n{0}: {1}장 교체 완료 — PowerPoint 에 열린 문서에서 바꿨습니다. 저장은 PowerPoint 가 합니다 (되돌리려면 PowerPoint 에서 Ctrl+Z. 바꾸기 전 상태의 백업: {bak})").format(sdb.short(cfg, deck), len(items), bak=bak))
            else:
                print(tr("\n{0}: {1}장 교체 완료 (백업: {bak})").format(sdb.short(cfg, deck), len(items), bak=bak))
    finally:
        ri.stop_app(app, was_running)
    print(tr("\n교체 {done}장 완료").format(done=done))
    status(cfg, db, lib)


def delete_from_deck(cfg, db, lib, deck, indexes, apply):
    """덱 파일에서 슬라이드 몇 장을 지운다 (화면의 덱 보기에서 Del). 라이브러리와 다른 덱은 그대로다.

    먼저 무엇을 지울지 보여 주고, apply 면 덱을 백업한 뒤 임시 복사본에서 지우고 확인해 원본에 덮어쓴다.
    """
    deck_file = sdb.deck_abs(cfg, deck)
    changed = tr("마지막 스캔 뒤에 덱이 바뀌었습니다. [다시 스캔] 후 다시 해 주세요.")
    cache = db.execute("SELECT data FROM deck_cache WHERE path = ?", (deck,)).fetchone()
    slides = {s["index"]: s for s in json.loads(cache[0])} if cache else {}
    indexes = sorted(set(indexes))
    bad = [i for i in indexes if i not in slides]
    if bad:
        raise SystemExit(tr("덱에 없는 번호입니다: {bad}").format(bad=bad))
    pres = live_doc(deck_file)   # 이 PC 의 PowerPoint 에 열려 있는 덱은 닫지 않고 열린 문서에서 지운다
    if pres is not None:
        # 열린 덱은 파일의 수정 시각이 아니라(자동 저장이 수시로 바꾼다) 열린 문서의 지금 내용이 스캔한 것과 같은지로 본다
        try:
            snap = live_copy(pres, deck_file, "snap")
        except Exception as e:
            raise SystemExit(tr("PowerPoint 가 응답하지 않습니다. 잠시 뒤 다시 해 주세요 ({0})").format(why(e)))
        now = scan_deck(snap)["slides"]
        if len(now) != len(slides) or any(now[i - 1]["h_text"] != slides[i]["h_text"] for i in indexes):
            raise SystemExit(changed)
        links = internal_links(snap)
    else:
        row = db.execute("SELECT mtime, size FROM decks WHERE path = ?", (deck,)).fetchone()
        try:
            st = deck_file.stat()
        except OSError:   # 그 사이에 옮기거나 지웠다
            raise SystemExit(changed)
        if not row or (row[0], row[1]) != (st.st_mtime, st.st_size):   # 번호가 어긋났을 수 있다
            raise SystemExit(changed)
        try:
            links = internal_links(peek(deck_file))
        except OSError:
            links = {}   # 지금은 읽을 수 없다 (다른 곳에서 열림 등). 아래에서 알린다
    print(tr("{0} 에서 {1}장을 지웁니다:").format(sdb.short(cfg, deck), len(indexes)))
    if pres is not None:
        print(tr("   ※ PowerPoint 에 열려 있는 덱 — 닫지 않고 열린 문서에서 지웁니다. 저장은 PowerPoint 가 하고, 되돌리기는 PowerPoint 의 Ctrl+Z 입니다"))
    for i in indexes:
        sid = db.execute("SELECT slide_id FROM usages WHERE deck_path = ? AND slide_index = ?", (deck, i)).fetchone()
        warn = tr("  ※ {0}번 슬라이드에서 이 장으로 가는 링크가 끊어집니다").format(', '.join(map(str, links[i]))) if i in links else ""
        print(f"   #{i:<3} {(sid[0] if sid else tr('라이브러리에 없음')):<14} {sdb.shown_title(slides[i].get('title') or '(제목없음)')[:36]}{warn}")
    if not apply:
        print(tr("\n--apply 를 붙이면 덱을 백업한 뒤 지웁니다. 라이브러리의 슬라이드는 그대로입니다."))
        return
    stamp = time.strftime("%Y%m%d_%H%M%S")
    if pres is not None:
        import slidelib_ppt   # 서로 불러 쓰는 모듈이라 여기서 가져온다
        import slidelib_sync
        uids = slidelib_sync.slide_uids(snap)
        keep = [s for s in now if s["index"] not in set(indexes)]
        bak = backup(lib, deck_file, stamp, snap)   # 지우기 전의 상태 (열린 문서를 떠낸 것)
        try:
            slidelib_ppt.delete_live(pres, [uids[i - 1] for i in indexes])
        except Exception as e:
            raise SystemExit(tr("지우지 못했습니다. 덱은 그대로입니다 ({0})").format(why(e)))
        after = scan_deck(live_copy(pres, deck_file, "check"))["slides"]
        if len(after) != len(keep) or any((a["h_full"], a["tags"]) != (k["h_full"], k["tags"]) for a, k in zip(after, keep)):
            raise SystemExit(tr("지운 뒤 남은 슬라이드가 예상과 다릅니다. PowerPoint 에서 Ctrl+Z 로 되돌려 주세요. 지우기 전 상태의 백업: {bak}").format(bak=bak))
        sdb.log(db, "덱에서 뺌", deck_path=deck, detail=tr("#{0} ({1}장), PowerPoint 에 열린 문서에서 지움 (저장은 PowerPoint 가), 백업 {bak}").format(', #'.join(map(str, indexes)), len(indexes), bak=bak))
        db.commit()
        print(tr("\n{0}: {1}장을 지웠습니다 — PowerPoint 에 열린 문서에서 지웠습니다. 저장은 PowerPoint 가 합니다 (되돌리려면 PowerPoint 에서 Ctrl+Z. 지우기 전 상태의 백업: {bak})").format(sdb.short(cfg, deck), len(indexes), bak=bak))
        sdb.rescan_usages(db, cfg)
        export_or_tell(db, lib)
        return
    if is_open(deck_file, open_in_powerpoint()):
        raise SystemExit(tr("덱이 다른 곳에서 열려 있거나 PowerPoint 가 응답하지 않습니다. 잠시 뒤 다시 해 주세요."))
    app, was_running = ri.start_app()
    try:
        tmp, seen = working_copy(deck_file)   # 임시 복사본에서 지우고 확인한 뒤 원본에 덮어쓴다. 실패하면 원본은 그대로다
        before = scan_deck(tmp)["slides"]
        if any(i > len(before) or before[i - 1]["h_text"] != slides[i]["h_text"] for i in indexes):
            raise SystemExit(tr("마지막 스캔 뒤에 덱이 바뀌었습니다. [다시 스캔] 후 다시 해 주세요."))
        app = ri.live_app(app)
        pres = app.Presentations.Open(str(tmp), 0, 0, 0)
        try:
            for i in reversed(indexes):   # 뒤에서부터 지워야 앞 번호가 밀리지 않는다
                pres.Slides(i).Delete()
            pres.Save()
        finally:
            pres.Close()
        after = scan_deck(tmp)["slides"]
        keep = [s for s in before if s["index"] not in set(indexes)]
        if len(after) != len(keep) or any((a["h_full"], a["tags"]) != (k["h_full"], k["tags"]) for a, k in zip(after, keep)):
            raise RuntimeError(tr("지운 뒤 남은 슬라이드가 달라져 덮어쓰지 않았습니다. 덱은 그대로입니다"))
        bak = put_back(lib, tmp, deck_file, stamp, seen)
    finally:
        ri.stop_app(app, was_running)
    sdb.log(db, "덱에서 뺌", deck_path=deck, detail=tr("#{0} ({1}장), 백업 {bak}").format(', #'.join(map(str, indexes)), len(indexes), bak=bak))
    db.commit()
    print(tr("\n{0}: {1}장을 지웠습니다 (백업: {bak})").format(sdb.short(cfg, deck), len(indexes), bak=bak))
    sdb.rescan_usages(db, cfg)   # 뒤 장의 번호가 당겨졌으므로 덱을 다시 읽는다
    export_or_tell(db, lib)


# ---------- remove: 라이브러리에서 제외 ----------

def remove(cfg, db, lib, ids, apply, reason="manual", action="제외", notes=None):
    """슬라이드를 라이브러리에서 뺀다. 파일은 지우지 않고 _removed 폴더로 옮긴다. 덱은 건드리지 않는다.

    reason = "manual": 사용자가 골라서 뺀 것. 내용을 기억해 두고 스캔해도 다시 등록하지 않는다.
    reason = "folder": 스캔 폴더를 뺄 때 자동으로 뺀 것. 그 내용이 다시 스캔 범위에 들어오면 되살린다.
    reason = "duplicate": 같은 내용이 다른 ID 로 이미 있어 뺀 것 (drop_duplicates). 그 내용은 남긴 ID 로 계속 알아본다.
    reason = "aged": 오래 안 써서 자동으로 뺀 것. 뺀 날 이전의 덱에서는 다시 등록하지 않지만, 그 뒤의 새 덱에 나타나면 다시 등록한다.
    action, notes: 작업 기록에 남길 이름과 ID 별 덧붙일 말.
    반환: 실제로 뺀 ID 목록 (파일이 열려 있는 것은 건너뛰고, 그 슬라이드의 파일과 기록은 그대로 둔다).
    """
    rows = {r[0]: r for r in db.execute("SELECT slide_id, prefix, seq, title, current_rev FROM slides")}
    unknown = [i for i in ids if i not in rows]
    if unknown:
        raise SystemExit(tr("라이브러리에 없는 ID 입니다: {unknown}").format(unknown=unknown))
    for sid in ids:
        n = db.execute("SELECT COUNT(*), COUNT(DISTINCT deck_path) FROM usages WHERE slide_id = ?", (sid,)).fetchone()
        print(tr("  {sid}  Rev {0}  {1}   (사용처 {2}건, 덱 {3}개)").format(rows[sid][4], sdb.shown_title(rows[sid][3])[:40], n[0], n[1], sid=sid))
    if not apply:
        print(tr("\n--apply 를 붙이면 위 슬라이드를 라이브러리에서 뺍니다. 파일은 _removed 폴더에 보관하고, 덱은 그대로 둡니다."))
        return []
    gone = []
    dest = lib / "_removed" / time.strftime("%Y%m%d_%H%M%S")
    dest.mkdir(parents=True, exist_ok=True)   # 같은 초에 두 번 제외해도 되게
    opened = open_in_powerpoint()
    for sid in ids:
        files = [lib / "slides" / f"{sid}.pptx", lib / "thumbs" / f"{sid}.png", *(lib / "slides" / "_history").glob(f"{sid}_r*.pptx")]
        if any(is_open(f, opened) for f in files if f.suffix == ".pptx"):
            print(tr("  {sid}: PowerPoint 에서 열려 있어 건너뜀").format(sid=sid))
            continue
        # 되살릴 때 대장에 다시 넣을 기록을 파일 옆에 남긴다
        record = {t: [list(r) for r in db.execute(f"SELECT * FROM {t} WHERE slide_id = ?", (sid,))]
                  for t in ("slides", "revisions", "rev_alias")}
        _, prefix, seq, title, rev = rows[sid]
        moves = None
        try:   # 기록을 먼저 쓰고 파일을 옮긴 뒤 대장을 고친다. 중간에 실패하면 모두 되돌려, 파일은 없는데 대장에는 남는 일이 없게 한다
            moves = Moves(lib, db)
            moves.making(dest / f"{sid}.json")
            (dest / f"{sid}.json").write_text(json.dumps(record, ensure_ascii=False, indent=1), encoding="utf-8")
            for f in files:
                if f.exists():
                    moves.move(f, dest / f.name)
            # 번호를 다시 쓰지 않도록 뺀 ID 를 남겨 둔다
            db.execute("INSERT OR REPLACE INTO removed (slide_id, prefix, seq, title, removed_at, reason) VALUES (?,?,?,?,?,?)",
                       (sid, prefix, seq, title, sdb.now(), reason))
            # 제외한 슬라이드의 내용을 적어 둔다. 직접 뺀 것은 스캔 때 다시 등록하지 않는 데 쓰고,
            # 완전히 삭제한 뒤에도 "예전에 제외한 것"임을 알아보는 데 쓴다
            db.execute("INSERT OR REPLACE INTO ignored SELECT h_text, slide_id FROM revisions WHERE slide_id = ?", (sid,))
            for t in ("slides", "revisions", "usages", "rev_alias"):
                db.execute(f"DELETE FROM {t} WHERE slide_id = ?", (sid,))
            sdb.log(db, action, slide_id=sid, detail=tr("Rev {rev}, 파일 보관 {dest}").format(rev=rev, dest=dest) + (f". {notes[sid]}" if notes and sid in notes else ""))
            moves.confirm(db)
            db.commit()
        except Exception as e:
            db.rollback()
            stuck = moves.undo() if moves else ""
            print(tr("  {sid}: 파일을 옮기지 못해 건너뜀 ({0})").format(why(e), sid=sid) + (f". {stuck}" if stuck else ""))
            continue
        moves.finish()
        gone.append(sid)
        for f in (lib / "thumbs" / "_history").glob(f"{sid}_r*.png"):   # 이전 Rev 의 그림은 다시 만들 수 있으므로 보관하지 않는다
            try:
                f.unlink()
            except OSError:
                pass
    drop_if_empty(dest)
    export_or_tell(db, lib)
    if gone:
        print(tr("\n제외 완료. 파일 보관 위치: {dest}").format(dest=dest))
    return gone


def drop_duplicates(cfg, db, lib, pairs, apply):
    """같은 내용이 서로 다른 ID 로 등록된 것을 정리한다. pairs: [(남길 ID, 지울 ID)]. 반환: 지운 ID 목록

    지울 ID 는 (1) 그 Rev 가 모두 남길 ID 에 그대로 있고(내용 해시가 같음) (2) 그 ID 를 쓰는 덱이 하나도 없어야 한다.
    그래서 지워도 덱·사용처·이력이 달라지지 않는다. 조건이 맞지 않는 쌍은 건너뛴다 (그런 것은 [합치기]로 한다).
    즐겨찾기·모음·키워드·메모는 남길 ID 로 옮기고, 파일은 _removed 에 보관한다 (되살릴 수 있다).
    """
    revs = {}
    for sid, h in db.execute("SELECT slide_id, h_full FROM revisions"):
        revs.setdefault(sid, set()).add(h)
    alive = {s for (s,) in db.execute("SELECT slide_id FROM slides")}
    used = {s for (s,) in db.execute("SELECT slide_id FROM usages UNION SELECT slide_id FROM unread_usages")}
    todo, notes = [], {}
    for keep, drop in pairs:
        why = (tr("남길 ID 가 없음") if keep not in alive else tr("지울 ID 가 없음") if drop not in alive
               else tr("지울 ID 의 Rev 가 남길 ID 에 모두 있지 않음") if not revs.get(drop, set()) <= revs.get(keep, set())
               else tr("지울 ID 를 쓰는 덱이 있음") if drop in used else "")
        print(f"  {drop} → {keep}" + (tr("   건너뜀: {why}").format(why=why) if why else ""))
        if not why:
            todo.append((keep, drop))
            notes[drop] = tr("{keep} 와 같은 내용이라 뺌 (중복 정리)").format(keep=keep)
    if not apply or not todo:
        print(tr("\n지울 것 {0}개").format(len(todo)) + ("" if apply else tr(". --apply 를 붙이면 정리합니다.")))
        return []
    for keep, drop in todo:   # 사용자가 붙인 표시는 남길 ID 로 모은다
        db.execute("INSERT OR IGNORE INTO collections (name, slide_id, added_at) SELECT name, ?, added_at FROM collections WHERE slide_id = ?",
                   (keep, drop))
        db.execute("DELETE FROM collections WHERE slide_id = ?", (drop,))
        (kw_k, memo_k), (kw_d, memo_d) = (db.execute("SELECT COALESCE(keywords,''), COALESCE(memo,'') FROM slides WHERE slide_id = ?", (s,)).fetchone()
                                          for s in (keep, drop))
        words = list(dict.fromkeys(w.strip() for w in (kw_k + "," + kw_d).split(",") if w.strip()))
        memo = memo_k if not memo_d or memo_d in memo_k else (memo_k + "\n" + memo_d).strip()
        db.execute("UPDATE slides SET keywords = ?, memo = ? WHERE slide_id = ?", (", ".join(words) or None, memo or None, keep))
    db.commit()
    return remove(cfg, db, lib, [d for _, d in todo], True, reason="duplicate", action="중복 정리", notes=notes)


def removed_list(db, lib):
    """[(ID, 제목, 제외한 때, 보관 폴더 또는 None, 까닭: manual 또는 folder)]"""
    out = []
    for sid, title, at, reason in db.execute(
            "SELECT slide_id, title, removed_at, COALESCE(reason, 'manual') FROM removed ORDER BY removed_at DESC, slide_id"):
        found = [d for d in sorted((lib / "_removed").iterdir()) if (d / f"{sid}.json").exists()] if (lib / "_removed").exists() else []
        out.append((sid, title, at, found[-1] if found else None, reason))
    return out


def restore(cfg, db, lib, ids, apply):
    """제외한 슬라이드를 되살린다: 보관 폴더의 파일을 제자리로 옮기고 대장 기록을 다시 넣는다."""
    known = {r[0]: r for r in removed_list(db, lib)}
    todo = []
    for sid in ids:
        if sid not in known:
            print(tr("  {sid}: 제외한 기록이 없음").format(sid=sid))
        elif known[sid][3] is None:
            print(tr("  {sid}: 보관 파일을 찾을 수 없음 (_removed 폴더에서 지워졌을 수 있음)").format(sid=sid))
        elif (lib / "slides" / f"{sid}.pptx").exists() or db.execute("SELECT 1 FROM slides WHERE slide_id = ?", (sid,)).fetchone():
            print(tr("  {sid}: 같은 ID 가 이미 라이브러리에 있음").format(sid=sid))
        else:
            print(tr("  {sid}  {0}   (제외한 때 {1})").format(sdb.shown_title(known[sid][1])[:40], known[sid][2], sid=sid))
            todo.append((sid, known[sid][3]))
    if not todo:
        print(tr("되살릴 슬라이드가 없습니다."))
        return
    if not apply:
        print(tr("\n--apply 를 붙이면 위 슬라이드를 라이브러리로 되살립니다."))
        return
    done = 0
    for sid, folder in todo:
        record = json.loads((folder / f"{sid}.json").read_text(encoding="utf-8"))
        moves = None
        try:   # 한 파일이라도 옮기지 못하면 모두 되돌린다 (반만 되살아나면 다시 되살릴 수도 없다)
            moves = Moves(lib, db)
            for f in list(folder.glob(f"{sid}*")):
                if f.suffix == ".png":
                    moves.move(f, lib / "thumbs" / f.name)
                elif f.name == f"{sid}.pptx":
                    moves.move(f, lib / "slides" / f.name)
                elif f.suffix == ".pptx":
                    moves.move(f, lib / "slides" / "_history" / f.name)
            moves.drop(folder / f"{sid}.json")
            for t in ("slides", "revisions"):
                for row in record[t]:
                    # 제외한 뒤에 대장에 열이 추가됐을 수 있으므로 열 이름을 적어서 넣는다 (추가된 열은 맨 뒤에 붙는다)
                    cols = [c[1] for c in db.execute(f"PRAGMA table_info({t})")][:len(row)]
                    db.execute(f"INSERT INTO {t} ({','.join(cols)}) VALUES ({','.join('?' * len(row))})", row)
            for row in record.get("rev_alias", []):
                db.execute("INSERT OR REPLACE INTO rev_alias VALUES (?,?,?,?)", row)
            db.execute("UPDATE slides SET category = prefix WHERE category IS NULL")
            db.execute("DELETE FROM removed WHERE slide_id = ?", (sid,))
            db.execute("DELETE FROM ignored WHERE slide_id = ?", (sid,))
            sdb.log(db, "되살림", slide_id=sid)
            moves.confirm(db)
            db.commit()
        except Exception as e:
            db.rollback()
            stuck = moves.undo() if moves else ""
            print(tr("  {sid}: 파일을 옮기지 못해 건너뜀 ({0})").format(why(e), sid=sid) + (f". {stuck}" if stuck else ""))
            continue
        moves.finish()
        drop_if_empty(folder)
        done += 1
    sdb.rescan_usages(db, cfg)   # 사용처 기록은 지워졌으므로 다시 스캔해서 채운다
    export_or_tell(db, lib)
    print(tr("\n되살림 {0}건 완료").format(done))


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="SlideLib")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("status")
    p = sub.add_parser("checkin")
    p.add_argument("ids", nargs="*")
    p.add_argument("-m", "--note", default="")
    p.add_argument("--apply", action="store_true")
    p = sub.add_parser("promote")
    p.add_argument("deck")
    p.add_argument("-m", "--note", default="")
    p.add_argument("--apply", action="store_true")
    p = sub.add_parser("update")
    p.add_argument("--deck", default="")
    p.add_argument("--id", action="append", default=[])
    p.add_argument("--include-modified", action="store_true")
    p.add_argument("--apply", action="store_true")
    for name in ("remove", "restore"):
        p = sub.add_parser(name)
        p.add_argument("ids", nargs="+")
        p.add_argument("--apply", action="store_true")
    sub.add_parser("removed")
    p = sub.add_parser("dedupe")
    p.add_argument("--apply", action="store_true")
    p = sub.add_parser("sync")
    p.add_argument("--apply", action="store_true")
    a = ap.parse_args()

    cfg = sdb.load_config()
    lib = Path(cfg["library_root"])
    db = sdb.connect(cfg)
    recover_moves(db, Path(cfg["library_root"]))
    if a.cmd == "status":
        status(cfg, db, lib)
    elif a.cmd == "checkin":
        checkin(cfg, db, lib, a.ids, a.note, a.apply)
    elif a.cmd == "promote":
        promote(cfg, db, lib, a.deck, a.note, a.apply)
    elif a.cmd == "update":
        update(cfg, db, lib, a.deck, a.id, a.include_modified, a.apply)
    elif a.cmd == "remove":
        remove(cfg, db, lib, a.ids, a.apply)
    elif a.cmd == "restore":
        restore(cfg, db, lib, a.ids, a.apply)
    elif a.cmd == "dedupe":
        n, size = dedupe_current(db, lib, a.apply)
        print(tr("현재 Rev 의 중복 사본 {n}개, {0:.0f}MB").format(size / 1e6, n=n) + (tr(" 삭제함") if a.apply else tr(" (--apply 를 붙이면 삭제)")))
    elif a.cmd == "sync":
        import slidelib_sync as sy
        plan = sy.make_plan(cfg, db)
        print(sy.describe(cfg, plan))
        if not (plan["files"] or plan["retag"]):
            sy.refresh_usages(cfg, db)
        elif a.apply:
            print(sy.summarize(sy.run(cfg, db, plan, lambda d, t, label: print(f"  {d}/{t}  {label}", flush=True))))
        else:
            print(tr("\n--apply 를 붙이면 진행합니다."))
    elif a.cmd == "removed":
        for sid, title, at, folder, reason in removed_list(db, lib):
            print(tr("  {sid}  {0}   제외 {at}  {1}").format(title[:40], tr('폴더를 뺄 때 자동') if reason == 'folder' else tr('직접'), sid=sid, at=at) + ("" if folder else tr("   (보관 파일 없음)")))


if __name__ == "__main__":
    main()
