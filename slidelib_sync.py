"""스캔 = 등록까지.

스캔 폴더의 모든 슬라이드를 읽어
  - 처음 보는 내용은 새 슬라이드(또는 기존 슬라이드의 새 Rev)로 등록하고
  - 태그가 있는 슬라이드를 덱에서 고쳤으면 자동으로 새 Rev 로 올리고
  - 교체 대상 폴더(작업 중인 덱)의 슬라이드에는 태그를 적는다.
표지·목차·간지·빈 슬라이드는 덱마다 고치는 것이므로 등록하지 않는다.

    plan = make_plan(cfg, db)      읽기만 한다 (PowerPoint 불필요)
    run(cfg, db, plan, ...)        PowerPoint 로 1장짜리 원본 파일을 만들고 대장에 기록한다
"""
import collections
import datetime
import difflib
import hashlib
import json
import os
import re
import shutil
import time
import zipfile
from pathlib import Path

from lxml import etree

import register_initial as ri
import slidelib as sl
import slidelib_db as sdb
from scan_folder import ONLINE_ONLY, slide_info
from slidelib_scan import NS, R_ID, _rels, scan_deck
from slidelib_i18n import tr

LINK_SIMILARITY = 0.7     # 태그가 없는 슬라이드를 "같은 장표의 개정"으로 잇는 최소 본문 유사도. 이보다 낮으면 별개 슬라이드로 등록한다
SLIDES_PER_MINUTE = 10    # 예상 시간 계산용 (원본 파일 변환 속도)
BIG_DECK = 30e6           # 이보다 큰 덱에서 여러 장을 뽑을 때는 필요한 장만 남긴 복사본을 먼저 만든다

class Rules:
    """설정의 업무 규칙을 스캔에 쓰기 좋게 바꿔 둔 것.

    분류: 간지 제목이 맞으면 그 분류, 간지가 없으면 스캔 폴더 아래의 폴더·파일 이름에 든 낱말(위의 규칙부터), 둘 다 아니면 기본 분류.
    새 슬라이드의 ID 는 분류와 상관없이 id_prefix 와 번호로 매긴다 (예: S-0001). 이미 붙은 ID(예전의 '기획-0005' 등)는 그대로 둔다.
    등록하지 않는 장: 첫 장의 글자가 cover_chars 보다 적으면 표지, 제목이 toc_titles 이면 목차.
    folder_date: 폴더 이름 앞의 YY_MMDD 를 덱의 날짜로 쓴다 (없으면 파일 수정일).
    """

    def __init__(self, cfg):
        cfg = sdb.with_defaults(dict(cfg))
        r = cfg["category_rules"]
        self.default = (r.get("default") or "공통").strip()
        self.id_prefix = cfg["id_prefix"]
        self.sections, self.words = {}, []   # 간지 제목(소문자) → 분류, [(낱말 소문자, 분류)]
        for p in r.get("rules", []):
            for t in p.get("dividers", []):
                if t.strip():
                    self.sections.setdefault(t.strip().lower(), p["category"])
            self.words += [(w.strip().lower(), p["category"]) for w in p.get("words", []) if w.strip()]
        self.cover_chars = int(cfg["cover_chars"])
        self.toc = {t.replace(" ", "").upper() for t in cfg["toc_titles"]}
        self.folder_date = bool(cfg["folder_date"])
        self.skip_media = bool(cfg["skip_media"])          # 동영상·오디오가 든 장은 등록하지 않는다 (크고, 고쳐 쓰는 일이 거의 없다)
        self.max_slide_mb = float(cfg["max_slide_mb"] or 0)   # 한 장(슬라이드 + 그 장의 그림·미디어)이 이보다 크면 등록하지 않는다. 0 = 끔
        self.copies_new = bool(cfg["copies_as_new"])       # 덱 안에서 복제해 고친 장은 원본 ID 의 개정이 아니라 새 슬라이드로 등록한다 (Known.mark_copies)
        # 덱을 읽은 결과(deck_cache)에는 표지·간지 판단이 들어 있으므로, 이 값이 바뀌면 덱을 다시 읽는다 (기본 접두어·낱말은 등록할 때만 쓴다)
        self.signature = hashlib.sha1(json.dumps([sorted(self.sections.items()), self.cover_chars, sorted(self.toc), self.skip_media, self.max_slide_mb,
                                                  CACHE_VERSION], ensure_ascii=False).encode("utf-8")).hexdigest()[:16]


CACHE_VERSION = 2   # deck_cache 에 담는 내용이 늘면 올린다 (2: 슬라이드 고유 번호 uid). 올리면 모든 덱을 한 번 다시 읽는다


VIDEO_EXT = {".mp4", ".m4v", ".mov", ".avi", ".wmv", ".mkv", ".mpg", ".mpeg", ".webm", ".asf", ".3gp"}
AUDIO_EXT = {".mp3", ".wav", ".m4a", ".wma", ".aac", ".flac", ".ogg", ".mid", ".midi"}


def slide_media(z, part, rels, names):
    """그 장이 쓰는 파일들: ("동영상"/"오디오"/"", 장 + 딸린 파일의 크기 바이트). 연결(External) 미디어는 rels 에 없으므로 세지 않는다."""
    size = z.getinfo(part).file_size
    kind = ""
    for target in set(rels.values()):
        if target in names and not target.startswith("ppt/slideLayouts"):
            size += z.getinfo(target).file_size
        ext = os.path.splitext(target)[1].lower()
        if ext in VIDEO_EXT:
            kind = "동영상"
        elif ext in AUDIO_EXT and kind != "동영상":
            kind = "오디오"
    return kind, size


RULES = Rules({})
ONLINE = "온라인 전용"   # 건너뛴 파일의 까닭: OneDrive 에만 있어 이 PC 에 내용이 없다


def use_rules(cfg):
    """설정의 업무 규칙을 쓴다. 스캔을 시작할 때, 그리고 화면에서 설정을 바꿨을 때 부른다."""
    global RULES
    RULES = Rules(cfg)
    return RULES


# ---------- 스캔 (읽기만) ----------

def scan_slides(path):
    """덱 1개의 슬라이드 정보 목록. 결과는 deck_cache 에 넣어 두고 덱이 바뀌지 않으면 다시 읽지 않는다."""
    scan = scan_deck(path)
    rules = RULES
    out, section, layouts = [], "", {}   # section: 지금까지 나온 간지가 정한 분류 (없으면 빈칸)
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        # PowerPoint 가 장마다 매기는 고유 번호(sldId). 복제하면 새 번호가 붙으므로, 같은 태그의 장 가운데 어느 것이 먼저 만들어졌는지 알 수 있다
        uids = [int(x.get("id")) for x in etree.fromstring(z.read("ppt/presentation.xml")).iterfind("p:sldIdLst/p:sldId", NS)]
        for s in scan["slides"]:
            root = etree.fromstring(z.read(s["part"]))
            title, chars, pics, hidden = slide_info(z, s["part"])
            text = "\n".join(t.text for t in root.iterfind(".//a:t", NS)
                             if t.text and t.text.strip() and etree.QName(t.getparent()).localname != "fld")
            rels = _rels(z, s["part"])
            media, size = slide_media(z, s["part"], rels, names)
            lay = next((v for v in rels.values() if "slideLayouts" in v), None)
            if lay not in layouts:
                layouts[lay] = (etree.fromstring(z.read(lay)).find("p:cSld", NS).get("name") or "") if lay else ""
            key = title.strip().lower()
            divider = ("구역 머리글" in layouts[lay] or "section header" in layouts[lay].lower()
                       or (key in rules.sections and chars < 40 and not pics))
            if divider and key in rules.sections:
                section = rules.sections[key]
            if s["index"] == 1 and (root.find(".//p:ph[@type='ctrTitle']", NS) is not None or chars < rules.cover_chars):
                skip = "표지"
            elif title.replace(" ", "").upper() in rules.toc:
                skip = "목차"
            elif divider:
                skip = "간지"
            elif chars < 10 and not pics:
                skip = "빈 슬라이드"
            elif media and rules.skip_media:
                skip = media
            elif rules.max_slide_mb and size > rules.max_slide_mb * 1e6:
                skip = "큰 파일"
            else:
                skip = ""
            out.append({"index": s["index"], "title": title, "chars": chars, "pics": pics, "hidden": hidden, "skip": skip,
                        "section": section, "text": text, "h_text": s["h_text"], "h_full": s["h_full"], "tags": s["tags"],
                        "media": media, "mb": round(size / 1e6, 1), "uid": uids[s["index"] - 1] if s["index"] <= len(uids) else None})
    return out


def deck_date(rel, mtime):
    """덱의 날짜: 폴더 이름의 YY_MMDD 를 우선하고(설정에서 끌 수 있다), 없으면 파일 수정일."""
    m = re.match(r"(\d\d)_(\d\d)(\d\d)", rel) if RULES.folder_date else None
    if m:
        y, mo, d = (int(x) for x in m.groups())
        try:
            return datetime.date(2000 + y, mo, max(d, 1))
        except ValueError:
            pass
    return datetime.date.fromtimestamp(mtime)


def slide_uids(path):
    """덱의 장마다의 고유 번호(sldId)를 덱의 순서대로."""
    with zipfile.ZipFile(path) as z:
        return [int(x.get("id")) for x in etree.fromstring(z.read("ppt/presentation.xml")).iterfind("p:sldIdLst/p:sldId", NS)]


def read_deck(p, st):
    """덱을 읽는다. 반환: (슬라이드 목록 또는 None, 오류 설명)

    방금 저장된 파일은 PowerPoint 나 OneDrive 가 잠깐 잡고 있어 읽히지 않을 수 있으므로, 최근 3분 안에 바뀐 파일은 몇 번 다시 시도한다.
    """
    tries = 8 if time.time() - st.st_mtime < 180 else 1
    for attempt in range(tries):
        try:
            return scan_slides(p), ""
        except Exception as e:
            error = f"{type(e).__name__}: {e}"
            if attempt + 1 < tries:
                time.sleep(2)
    return None, error


LIVE_DIRTY = -1.0   # deck_cache.mtime 에 적는 표시: 열린 문서의 저장 안 한 상태를 읽은 것이라 파일과 맞지 않는다 (다음에는 꼭 다시 읽는다)


def read_live(pres, p, dirty):
    """PowerPoint 에 열려 있는 덱을 읽는다. 저장 안 한 편집이 있으면 열린 문서의 지금 상태를 떠내 읽고, 없으면 파일의 사본을 읽는다
    (자동 저장으로 열린 파일은 직접 열 수 없고 복사는 된다). 반환: (슬라이드 목록 또는 None, 저장 안 한 상태를 읽었는가)

    PowerPoint 가 바빠(글 입력 중, 대화 상자) 떠내지 못하면 파일의 사본으로 읽는다 — 마지막으로 저장된 모습이다.
    """
    import slidelib_ppt   # 서로 불러 쓰는 모듈이라 여기서 가져온다
    tmp = ri.TMP / "live" / (hashlib.sha1(str(p).lower().encode("utf-8")).hexdigest()[:10] + p.suffix)
    tmp.parent.mkdir(parents=True, exist_ok=True)
    try:
        if dirty is not False:   # 저장 안 한 편집이 있거나, 있는지 물을 수 없었다
            try:
                slidelib_ppt.snapshot(pres, tmp)
                return scan_slides(tmp), True
            except Exception:
                pass
        shutil.copy2(p, tmp)
        return scan_slides(tmp), False
    except Exception:
        return None, False
    finally:
        tmp.unlink(missing_ok=True)


def load_rows(cfg, db):
    """스캔 폴더의 모든 슬라이드 → (rows, 건너뛴 파일). 바뀌지 않은 덱은 캐시에서 읽는다 (업무 규칙이 바뀌었으면 다시 읽는다).

    건너뛴 파일: [(보여 줄 짧은 경로, 까닭, 전체 경로)]. 까닭이 ONLINE 이면 OneDrive 에만 있어 내용을 읽을 수 없는 파일이다
    (읽으면 몰래 내려받게 되므로 읽지 않는다. 화면에서 사용자가 골라 받는다).
    이 PC 의 PowerPoint 에 열려 있는 덱은 열린 문서의 지금 상태로 읽는다 (row["live"] = True). PowerPoint 를 닫지 않아도 스캔할 수 있게.
    """
    import slidelib_ppt   # 서로 불러 쓰는 모듈이라 여기서 가져온다
    sig = use_rules(cfg).signature
    cache = {p: (m, sz, d, r) for p, m, sz, d, r in db.execute("SELECT path, mtime, size, data, rules FROM deck_cache")}
    opened = slidelib_ppt.live_decks()   # 이 스레드에서만 쓰는 열린 문서들
    rows, skipped, seen = [], [], set()
    for folder in cfg["scan_folders"]:
        folder = Path(folder)
        if not folder.is_dir():
            skipped.append((str(folder), tr("폴더를 찾을 수 없음"), str(folder)))
            continue
        for p in sorted(folder.rglob("*.pptx")):
            key = str(p.resolve()).lower()
            if p.name.startswith("~$") or key in seen:   # 스캔 폴더가 서로 겹쳐도 한 번만 읽는다
                continue
            seen.add(key)
            path = str(p)
            try:
                st = p.stat()
            except OSError:   # 목록을 만드는 사이에 옮기거나 지웠다
                skipped.append((sdb.short(cfg, path), tr("읽는 사이에 없어짐"), path))
                continue
            if st.st_file_attributes & ONLINE_ONLY:
                skipped.append((sdb.short(cfg, path), ONLINE, path))
                continue
            c = cache.get(path)
            pres = slidelib_ppt.find_live(p, opened) if opened else None
            dirty = slidelib_ppt.unsaved(pres) if pres is not None else False
            slides = None
            if c and (c[0], c[1], c[3]) == (st.st_mtime, st.st_size, sig) and dirty is False:
                slides = json.loads(c[2])   # 파일이 그대로이고, 열려 있더라도 저장 안 한 편집이 없다
            elif pres is not None:          # 열려 있는 덱: 열린 문서의 지금 상태로 읽는다
                slides, was_dirty = read_live(pres, p, dirty)
                if slides is not None:
                    db.execute("INSERT OR REPLACE INTO deck_cache (path, mtime, size, data, rules) VALUES (?,?,?,?,?)",
                               (path, LIVE_DIRTY if was_dirty else st.st_mtime, st.st_size, json.dumps(slides, ensure_ascii=False), sig))
            if slides is None:
                slides, error = read_deck(p, st)
                if slides is not None:
                    db.execute("INSERT OR REPLACE INTO deck_cache (path, mtime, size, data, rules) VALUES (?,?,?,?,?)",
                               (path, st.st_mtime, st.st_size, json.dumps(slides, ensure_ascii=False), sig))
                elif c:   # 대장에서 덱이 통째로 빠지지 않도록 지난 스캔 결과를 쓴다. 캐시는 그대로 두므로 다음 스캔에서 다시 읽는다
                    slides = json.loads(c[2])
                    skipped.append((sdb.short(cfg, path), tr("지금은 읽을 수 없어 지난 스캔 결과를 사용함 ({error})").format(error=error), path))
                else:
                    skipped.append((sdb.short(cfg, path), error, path))
                    continue
            rel = str(p.relative_to(folder))
            date = deck_date(rel, st.st_mtime)
            updatable = sdb.is_updatable(cfg, path)
            for s in slides:
                rows.append(dict(s, deck=path, rel=rel, mtime=st.st_mtime, size=st.st_size, date=date, n=len(slides), updatable=updatable,
                                 live=pres is not None))
    alive = {r["deck"] for r in rows}
    for path in cache:
        if path not in alive:
            db.execute("DELETE FROM deck_cache WHERE path = ?", (path,))
    db.commit()
    return rows, skipped


# ---------- 판별 ----------

class Known:
    """대장에 등록된 내용. 덱의 슬라이드가 어느 슬라이드의 어느 Rev 인지 찾는 데 쓴다."""

    def __init__(self, db):
        self.current = dict(db.execute("SELECT slide_id, current_rev FROM slides"))
        self.by_full, self.by_text = {}, {}
        self.own_full = collections.defaultdict(dict)   # 슬라이드 ID → {전체 해시: Rev}
        self.texts = collections.defaultdict(lambda: collections.defaultdict(set))   # 슬라이드 ID → {텍스트 해시: 그 내용인 Rev 들}
        self.revs = collections.defaultdict(set)
        # 직접 제외한 슬라이드의 내용: 스캔해도 다시 등록하지 않는다 (폴더를 뺄 때 자동 제외한 것은 해당하지 않는다)
        self.ignored = {h for (h,) in db.execute(
            "SELECT i.h_text FROM ignored i JOIN removed r ON r.slide_id = i.slide_id WHERE COALESCE(r.reason, 'manual') = 'manual'")}
        # 오래 안 써서 자동 제외한 내용: 그때까지의 덱(제외한 날 이전 날짜)에서는 다시 등록하지 않지만, 그 뒤의 새 덱에 나타나면 다시 등록한다
        self.aged = {}
        for h, at in db.execute("SELECT i.h_text, r.removed_at FROM ignored i JOIN removed r ON r.slide_id = i.slide_id WHERE r.reason = 'aged'"):
            self.aged[h] = max(self.aged.get(h, ""), (at or "")[:10])
        # 태그를 아직 고쳐 적지 못한 장: (덱, ID, 태그의 Rev, 태그의 내용 해시) → 그 장이 실제로 담고 있던 내용 (refresh_usages 가 적는다)
        self.stale = {(deck, sid, rev, tag): h for deck, sid, rev, tag, h in db.execute(
            "SELECT deck_path, slide_id, tag_rev, tag_hash, h_full FROM stale_tags")}
        # 쓰는 덱이 없어 정리한 Rev 의 내용 (다시 나타나면 새로 등록한다. 같은 번호의 새 Rev 로 잘못 보지 않는 데 쓴다)
        self.gone = {h for (h,) in db.execute(
            "SELECT i.h_text FROM ignored i JOIN removed r ON r.slide_id = i.slide_id WHERE r.reason = 'unused'")}
        # 내용을 예전 것으로 되돌린 개정이면 같은 해시가 두 Rev 에 있다. Rev 순으로 넣어 높은 Rev 가 남게 한다
        for sid, rev, h_full, h_text in db.execute("SELECT slide_id, rev, h_full, h_text FROM revisions ORDER BY rev"):
            self.add(sid, rev, h_full, h_text)
        # 별칭: 같은 Rev 를 PowerPoint 가 다시 저장했을 때의 해시. 원래 해시가 없는 자리만 채운다
        for h_full, h_text, sid, rev in db.execute("SELECT h_full, h_text, slide_id, rev FROM rev_alias"):
            if sid in self.current:
                self.by_full.setdefault(h_full, (sid, rev))
                self.by_text.setdefault(h_text, (sid, rev))
                self.own_full[sid].setdefault(h_full, rev)
                self.texts[sid][h_text].add(rev)
        # 직접 뺀 내용이라도 글·그림이 같은 Rev 가 라이브러리에 남아 있으면 막지 않는다. 막으면 남은 쪽까지 사용처에서 사라진다
        registered = {h for texts in self.texts.values() for h in texts}
        self.ignored -= registered
        self.aged = {h: at for h, at in self.aged.items() if h not in registered}
        if self.current and not self.revs:   # 대장을 못 읽은 채 스캔하면 모든 장을 새것으로 등록해 버린다 (2026-11-06 에 실제로 일어남). 미리 막는다
            raise SystemExit(tr("대장의 Rev 정보를 읽지 못했습니다. 스캔을 멈춥니다. (slides 는 있는데 revisions 가 비어 있음)"))
        self.copies = set()   # 덱 안에서 복제해 고친 장 {(덱, 번호)} — mark_copies 가 채운다

    def mark_copies(self, rows):
        """한 덱 안에서 복제해 고친 장을 찾아 self.copies 에 적는다. classify 는 그런 장의 태그를 믿지 않고 내용으로만 본다.

        PowerPoint 에서 슬라이드를 복제하면 태그(ID·Rev)도 복제된다. 그래서 복제해 다른 내용으로 고친 장이 원본 ID 의 개정(또는 충돌)으로 보였다.
        규칙: 한 덱에서 같은 ID 의 주인은 한 장 — 고유 번호(uid)가 가장 작은, 먼저 만들어진 장이다. 주인은 전처럼 본다(고쳤으면 새 Rev·충돌).
        나머지 가운데 내용이 그 ID 의 어느 Rev 와도 다르고 주인의 내용과도 다른 장이 복제본이다 → 새 슬라이드로 등록된다.
        내용이 Rev 그대로인 장(같은 슬라이드를 두 번 쓴 것)은 건드리지 않는다. 덱이 다르면 해당하지 않는다.
        """
        self.copies = set()
        if not RULES.copies_new:
            return
        groups = collections.defaultdict(list)
        for r in rows:
            sid = r["tags"].get("SLIDE_ID")
            if r.get("deck") and sid in self.current and not self.skip(r):
                groups[(r["deck"], sid)].append(r)
        for (deck, sid), rs in groups.items():
            if len(rs) < 2:
                continue
            owner = min(rs, key=lambda r: (r.get("uid") or r["index"], r["index"]))   # 예전 캐시에 uid 가 없으면 앞에 있는 장을 주인으로
            for r in rs:
                if r is owner or r["h_full"] == owner["h_full"]:
                    continue
                u = classify(r, self)
                if u and u["sid"] == sid and u["state"] in ("로컬수정", "충돌"):
                    self.copies.add((deck, r["index"]))

    def skip(self, row):
        """이 장은 등록 대상이 아닌가: 표지·간지 등 규칙, 직접 제외한 내용, 오래 안 써 제외한 내용(그 뒤의 새 덱이면 아님)."""
        h = row["h_text"]
        return bool(row["skip"]) or h in self.ignored or (h in self.aged and str(row.get("date") or "") <= self.aged[h])

    def add(self, sid, rev, h_full, h_text):
        self.by_full[h_full] = self.by_text[h_text] = (sid, rev)
        self.own_full[sid][h_full] = rev
        self.texts[sid][h_text].add(rev)
        self.revs[sid].add(rev)
        self.current[sid] = max(self.current.get(sid, 0), rev)

    def lookup(self, row):
        """내용으로 찾기: 배치까지 같은 것을 먼저, 없으면 글·그림이 같은 것."""
        return self.by_full.get(row["h_full"]) or self.by_text.get(row["h_text"])


def classify(row, K):
    """덱의 슬라이드 하나를 판별한다. 등록되지 않은 내용이거나 등록하지 않는 슬라이드면 None.

    반환: {"sid", "rev", "state": 최신/구버전/로컬수정/충돌, "basis": 태그/내용 일치, "retag": 덱의 태그를 고쳐 써야 하는가}
    """
    if K.skip(row):
        return None

    def use(sid, rev, basis, retag, state=None):
        return {"sid": sid, "rev": rev, "basis": basis, "retag": retag,
                "state": state or ("최신" if rev == K.current[sid] else "구버전")}

    if (row.get("deck"), row["index"]) in K.copies:   # 덱 안에서 복제해 고친 장: 태그는 원본의 것이므로 믿지 않는다. 등록된 내용이면 그것, 아니면 새 내용
        hit = K.lookup(row)
        return use(*hit, "내용 일치", True) if hit else None
    t = row["tags"]
    sid = t.get("SLIDE_ID")
    if sid in K.current:
        rev = int(t.get("REV") or 0)
        if t.get("CONTENT_HASH") == sl.HASH_PENDING and t.get("TEXT_HASH") == row["h_text"] and rev in K.revs[sid]:
            return use(sid, rev, "태그", True)   # 크기가 다른 덱에 넣은 것. 글·그림이 그대로면 같은 Rev 이고, 이 덱에서의 해시를 태그에 적는다
        same =(t.get("CONTENT_HASH"), t.get("TEXT_HASH")) == (row["h_full"], row["h_text"]) or not t.get("CONTENT_HASH")
        if same and rev in K.revs[sid]:
            where = K.texts[sid].get(row["h_text"])
            if where and rev not in where:   # 슬라이드를 합치면서 Rev 번호가 다시 매겨졌다. 태그의 번호 대신 내용이 가리키는 Rev 로 본다
                return use(sid, max(where), "태그", True)
            # 그 Rev 를 다른 슬라이드로 떼어 낸(분리, Rev 만 제외 후 되살림) 뒤 같은 번호의 새 Rev 가 생겼다. 내용이 가리키는 슬라이드로 본다
            if not where and t.get("CONTENT_HASH") and K.by_full.get(row["h_full"], (sid,))[0] != sid:
                return use(*K.by_full[row["h_full"]], "내용 일치", True)
            if not where and row["h_text"] in K.gone:   # 정리한 옛 Rev 의 내용이 든 덱이 다시 나타났다 (그 번호는 이제 다른 내용의 Rev 다)
                return None
            return use(sid, rev, "태그", False)
        if row["h_full"] in K.own_full[sid]:              # 내용이 이 슬라이드의 다른 Rev 와 같다 = 태그만 낡았다
            return use(sid, K.own_full[sid][row["h_full"]], "태그", True)
        if row["h_full"] in K.by_full:                    # 다른 슬라이드로 떼어 낸 Rev 와 같다
            return use(*K.by_full[row["h_full"]], "내용 일치", True)
        if same and rev not in K.revs[sid]:               # 태그의 Rev 가 대장에서 빠졌고(정리·분리) 내용은 태그대로다: 고친 것이 아니라 등록되지 않은 내용이다
            hit = K.by_text.get(row["h_text"])
            return use(*hit, "내용 일치", True) if hit else None
        # 여기부터는 덱에서 고친 것이다. 바탕은 보통 태그의 Rev 인데, 덱이 열려 있어 태그를 고쳐 적지 못한 장은 그때 담고 있던 Rev 가 바탕이다
        # (태그만 보면 최신본을 고친 것이 '구버전을 고친 충돌'로 보인다. 실제로 그런 적이 있다)
        rev = K.own_full[sid].get(K.stale.get((row.get("deck"), sid, rev, t.get("CONTENT_HASH"))), rev)
        if rev == K.current[sid]:
            return use(sid, rev, "태그", False, "로컬수정")   # 최신본을 이 덱에서 고쳤다 → 스캔 때 새 Rev 로 올린다
        return use(sid, rev, "태그", False, "충돌")          # 구버전을 고쳤다 → 자동으로 정할 수 없다
    hit = K.lookup(row)
    return use(*hit, "내용 일치", True) if hit else None


def backfill_ignored(cfg, db):
    """예전에 제외한 슬라이드는 내용 기록이 보관 폴더의 json 에만 있다. 한 번 읽어 ignored 표에 넣는다."""
    have = {s for (s,) in db.execute("SELECT DISTINCT slide_id FROM ignored")}
    for (sid,) in db.execute("SELECT slide_id FROM removed").fetchall():
        if sid in have:
            continue
        for f in Path(cfg["library_root"]).glob(f"_removed/*/{sid}.json"):
            for rev in json.loads(f.read_text(encoding="utf-8"))["revisions"]:
                db.execute("INSERT OR REPLACE INTO ignored VALUES (?,?)", (rev[3], sid))
    db.commit()


def refresh_usages(cfg, db, rows=None, skipped=None):
    """decks, usages, stale_tags 를 새로 만든다. 반환: 건너뛴 파일."""
    if rows is None:
        rows, skipped = load_rows(cfg, db)
    backfill_ignored(cfg, db)
    K = Known(db)
    K.mark_copies(rows)
    # 읽지 못한 덱(OneDrive 에만 있음 등)에 들어 있던 Rev 는 사용처에서 빠지므로 따로 기억해 둔다. '쓰는 덱이 없는 Rev'로 정리하지 않기 위해서다
    unread = held_unread(cfg, db, {r["deck"] for r in rows}, skipped)
    db.execute("DELETE FROM unread_usages")
    db.executemany("INSERT INTO unread_usages VALUES (?,?,?)", sorted(unread))
    db.execute("DELETE FROM decks")
    db.execute("DELETE FROM usages")
    decks = collections.defaultdict(list)
    for r in rows:
        decks[r["deck"]].append(r)
    outside = set()   # 라이브러리에 없는 장의 내용 (덱 보기의 회색 칸 그림을 남겨 둘 것)
    # 태그가 낡은 장(내용은 다른 Rev 인데 덱이 열려 있어 태그를 고쳐 적지 못함)이 담은 내용을 적어 둔다. 그 장을 다시 고쳤을 때 바탕 Rev 를 아는 데 쓴다.
    # 같은 덱에 같은 태그로 태그대로인 장도 있으면(복제) 어느 장을 고친 것인지 알 수 없으므로 적지 않는다
    stale, plain = {}, set()
    for deck, rs in decks.items():
        db.execute("INSERT INTO decks (path, slide_count, size, mtime, updatable, scanned_at, skipped) VALUES (?,?,?,?,?,?,?)",
                   (deck, len(rs), rs[0]["size"], rs[0]["mtime"], int(rs[0]["updatable"]), sdb.now(),
                    sum(K.skip(r) for r in rs)))
        for r in rs:
            u = classify(r, K)
            if u:
                db.execute("INSERT INTO usages VALUES (?,?,?,?,?,?,?,?,?)",
                           (deck, r["index"], u["sid"], u["rev"], u["state"], u["basis"], r["title"], r["h_full"], r["h_text"]))
                if u["state"] in ("충돌", "로컬수정"):   # 덱에서 고친 모습도 라이브러리에 없는 그림이다
                    outside.add(r["h_full"])
                t = r["tags"]
                if u["basis"] == "태그" and t.get("SLIDE_ID") == u["sid"]:
                    key = (deck, u["sid"], int(t.get("REV") or 0), t.get("CONTENT_HASH"))
                    if u["state"] in ("충돌", "로컬수정"):
                        if K.stale.get(key) in K.own_full[u["sid"]]:   # 낡은 태그인 채로 다시 고친 장: 바탕을 계속 기억한다
                            stale[key] = K.stale[key]
                    elif u["rev"] == key[2]:
                        plain.add(key)
                    else:
                        stale[key] = r["h_full"]
            else:
                outside.add(r["h_full"])
    db.execute("DELETE FROM stale_tags")
    db.executemany("INSERT INTO stale_tags VALUES (?,?,?,?,?)", [(*key, h) for key, h in stale.items() if key not in plain])
    db.commit()
    prune_pages(Path(cfg["library_root"]), outside)
    return skipped or []


def page_thumbs(lib):
    """덱 보기에서 라이브러리에 없는 장(표지·간지·제외·미등록)의 그림을 넣어 두는 곳. 이름은 그 장의 전체 해시다."""
    return lib / "thumbs" / "_pages"


def prune_pages(lib, keep):
    """더 이상 라이브러리 밖에 있지 않은 장(등록됐거나 덱에서 지워짐)의 그림을 지운다. 다시 만들 수 있는 것이다.
    못 읽은 덱(OneDrive 전용 등)은 덱 보기에 나오지 않으므로 그 장의 그림도 지운다 (받은 뒤 다시 만든다)."""
    folder = page_thumbs(lib)
    if not folder.is_dir():
        return
    for f in folder.glob("*.png"):
        if f.stem not in keep:
            f.unlink(missing_ok=True)


def quick_check(cfg, db):
    """프로그램을 켤 때의 확인: 바뀐 덱만 다시 읽어 할 일을 계산하고 사용처를 맞춘다. PowerPoint 를 쓰지 않고 등록도 하지 않는다.

    반환: (계획, 사용처가 바뀌었는가). 사용처 엑셀은 바뀌었을 때만 다시 쓴다 (OneDrive 가 매번 올리지 않게).
    """
    def digest():
        rows = db.execute("SELECT deck_path, slide_index, slide_id, rev, state FROM usages ORDER BY deck_path, slide_index").fetchall()
        decks = db.execute("SELECT path, slide_count, updatable FROM decks ORDER BY path").fetchall()   # 교체 대상 폴더를 바꾼 것도 바뀐 것으로 본다
        return hashlib.sha1(repr((rows, decks)).encode("utf-8")).hexdigest()

    before = digest()
    plan = make_plan(cfg, db)
    refresh_usages(cfg, db)
    changed = digest() != before
    if changed:
        try:
            sdb.export_where_used(db, Path(cfg["library_root"]) / tr("사용처.xlsx"))
        except PermissionError:   # 엑셀에서 열어 둔 경우. 다음에 다시 쓴다
            pass
    return plan, changed


# ---------- 계획 ----------

def category_for(row):
    """새로 등록하는 슬라이드의 분류: 간지가 정한 것 → 폴더·파일 이름의 낱말 → 기본 분류 (설정의 분류 규칙)."""
    if row["section"] and row["section"] != "공통":   # '공통'은 예전 캐시에 남은 '간지 없음' 표시
        return row["section"]
    low = row.get("rel", row["deck"]).lower()   # 스캔 폴더 위의 경로는 보지 않는다 (모든 덱에 같은 낱말이 걸리지 않게)
    return next((c for key, c in RULES.words if key in low), RULES.default)


def rev_spec(content):
    """내용 하나 → Rev 로 등록할 정보. 원본 파일은 가장 작은 덱에서 뽑는다(빠르다). 출처로는 처음 나온 덱을 적는다."""
    first = min(content["rows"], key=lambda r: (r["date"], r["deck"], r["index"]))
    src = min(content["rows"], key=lambda r: (r["size"], r["deck"], r["index"]))
    last = max(content["rows"], key=lambda r: (r["date"], r["deck"], -r["index"]))
    return {"h_text": src["h_text"], "h_full": src["h_full"], "first_seen": first["date"].isoformat(), "deck": first["deck"],
            "index": first["index"], "src_deck": src["deck"], "src_index": src["index"], "src_uid": src.get("uid"), "title": last["title"],
            "text": last["text"], "src_text": src["text"], "prefix": RULES.id_prefix, "category": category_for(last)}


def link_contents(items):
    """제목이 같은 내용들을 계보(오래된 것 → 최신)로 묶는다. 같은 덱에 함께 있으면 별개 장표로 본다."""
    clusters = []
    for c in sorted(items, key=lambda c: (c["first"], c["first_mtime"]), reverse=True):   # 최신 것부터
        best, best_key = None, None
        for cl in clusters:
            if any(c["decks"] & m["decks"] for m in cl):
                continue
            oldest = cl[-1]
            sm = difflib.SequenceMatcher(None, c["text"], oldest["text"], autojunk=False)
            if sm.quick_ratio() < LINK_SIMILARITY:   # 빠른 상한으로 먼저 거른다
                continue
            sim = sm.ratio()
            key = (round(sim, 2), -abs(c["pos"] - oldest["pos"]))
            if sim >= LINK_SIMILARITY and (best_key is None or key > best_key):
                best, best_key = cl, key
        if best is None:
            clusters.append([c])
        else:
            best.append(c)
    return [cl[::-1] for cl in clusters]


def make_plan(cfg, db, rows=None, skipped=None):
    if rows is None:
        rows, skipped = load_rows(cfg, db)
    backfill_ignored(cfg, db)
    K = Known(db)
    opened = sl.open_in_powerpoint()   # 자동 저장으로 열어 잠금 파일이 없는 덱도 찾는다
    # 이 PC 의 PowerPoint 에 열린 덱(live)은 열린 문서의 지금 상태로 읽었으므로 건너뛰지 않는다: 스냅숏에서 뽑고 태그는 열린 문서에 적는다.
    # 잠금 파일만 있는 덱(다른 PC 에서 열림 등)은 전처럼 건너뛴다
    live = {r["deck"] for r in rows if r.get("live")}
    open_decks = {d for d in {r["deck"] for r in rows} - live if sl.is_open(Path(d), opened)}
    plan = {"promote": [], "conflicts": [], "new_slides": [], "new_revs": [], "restore": [], "gone_decks": [], "purge": [],
            "skipped_open": sorted(open_decks), "live_decks": sorted(live),
            "skipped_files": skipped or [], "decks": len({r["deck"] for r in rows}), "slides": len(rows)}

    # 스캔 폴더를 뺄 때 자동으로 제외했던 슬라이드가 다시 스캔 범위에 들어왔으면 되살린다 (원래 ID 와 이력 그대로).
    # 보관 파일을 완전히 삭제한 것은 되살릴 수 없으므로, 아래에서 처음 보는 내용으로 새로 등록된다
    seen = {r["h_text"] for r in rows if not r["skip"]}
    for sid, _, _, folder, reason in sl.removed_list(db, Path(cfg["library_root"])):
        if reason != "folder" or folder is None:
            continue
        revs = json.loads((folder / f"{sid}.json").read_text(encoding="utf-8"))["revisions"]   # (ID, Rev, 전체 해시, 텍스트 해시, …)
        if any(rev[3] in seen for rev in revs):
            plan["restore"].append(sid)
            for rev in revs:
                K.add(sid, rev[1], rev[2], rev[3])

    # 라이브러리 원본 파일을 직접 고친 슬라이드 → 스캔 때 새 Rev 로 올린다 (체크인)
    edited = {c[0] for c in sl.changed_library(db, Path(cfg["library_root"])) if c[4] is None}
    plan["checkin"] = sorted(edited)

    K.mark_copies(rows)   # 덱 안에서 복제해 고친 장은 원본의 개정·충돌이 아니라 새 내용으로 본다 (아래 2에서 새 슬라이드로 등록)
    order = sorted(rows, key=lambda r: (r["date"], r["deck"], r["index"]))
    cls = [(r, classify(r, K)) for r in order]
    used_in = collections.defaultdict(set)   # (슬라이드, Rev) → 그 Rev 가 그대로 들어 있는 장 (덱, 번호)
    for r, u in cls:
        if u and u["state"] in ("최신", "구버전"):
            used_in[(u["sid"], u["rev"])].add((r["deck"], r["index"]))
    scanned = {r["deck"] for r in rows}
    held = held_unread(cfg, db, scanned, skipped)   # 지금 읽지 못한 덱(OneDrive 에만 있음 등)이 쓰던 것. 쓰이는 것으로 친다
    for deck, sid, rev in held:
        used_in[(sid, rev)].add((deck, 0))

    # 1) 태그가 있는 슬라이드를 덱에서 고친 것 → 자동으로 새 Rev
    handled = set()
    promoted_now = set()
    for r, u in cls:
        if not u or u["state"] not in ("로컬수정", "충돌"):
            continue
        sid = u["sid"]
        handled.add((r["deck"], r["index"]))
        if r["h_full"] in K.own_full[sid]:
            continue   # 방금 다른 덱에서 같은 내용으로 올라갔다 (복제한 덱). 태그만 고치면 된다
        if sid in edited:   # 덱에서도 고치고 라이브러리 원본도 고쳤다: 원본을 새 Rev 로 올리고, 덱의 것은 사람이 정한다
            plan["conflicts"].append({"sid": sid, "deck": r["deck"], "index": r["index"], "title": r["title"],
                                      "why": tr("라이브러리 원본도 고쳐져 있습니다. 원본이 새 Rev 가 됩니다")})
            continue
        if u["state"] == "충돌" or sid in promoted_now:
            why = tr("구버전(r%d)을 고쳤습니다. 최신은 r%d") % (u["rev"], K.current[sid]) if u["state"] == "충돌" else tr("같은 Rev 를 다른 덱에서도 다르게 고쳤습니다")
            plan["conflicts"].append({"sid": sid, "deck": r["deck"], "index": r["index"], "title": r["title"], "why": why})
            continue
        if r["deck"] in open_decks:
            continue   # 편집 중일 수 있다. 닫은 뒤 다음 스캔에서 올린다
        cur = K.current[sid]
        src = db.execute("SELECT source_deck FROM revisions WHERE slide_id = ? AND rev = ?", (sid, cur)).fetchone()
        try:
            same_deck = bool(src and src[0]) and str(sdb.deck_abs(cfg, src[0])) == r["deck"]
        except FileNotFoundError:
            same_deck = False
        # 같은 덱에서 연달아 고친 것은 Rev 를 늘리지 않고 덮어쓴다. 그 Rev 가 어디에서도 그대로 쓰이지 않을 때만이다:
        # 다른 덱은 물론, 같은 덱의 다른 장(복제해 둔 장)이 그 Rev 를 그대로 쓰고 있어도 덮어쓰면 그 장의 내용이 대장에서 사라진다
        collapse = same_deck and not used_in[(sid, cur)]
        rev = cur if collapse else cur + 1
        plan["promote"].append({"sid": sid, "rev": rev, "collapse": collapse, "h_full": r["h_full"], "h_text": r["h_text"],
                                "title": r["title"], "text": r["text"], "src_text": r["text"], "deck": r["deck"], "index": r["index"],
                                "src_deck": r["deck"], "src_index": r["index"], "src_uid": r.get("uid"),
                                "first_seen": datetime.date.today().isoformat()})
        promoted_now.add(sid)
        K.add(sid, rev, r["h_full"], r["h_text"])

    # 2) 처음 보는 내용 → 계보로 묶어 새 슬라이드 또는 기존 슬라이드의 새 Rev
    contents = {}
    for r in order:
        if K.skip(r) or (r["deck"], r["index"]) in handled:
            continue
        c = contents.setdefault(r["h_text"], {"rows": [], "decks": set(), "known": None})
        c["rows"].append(r)
        c["decks"].add(r["deck"])
        hit = classify(r, K)
        if hit and (c["known"] is None or hit["rev"] > c["known"][1]):
            c["known"] = (hit["sid"], hit["rev"])
        if (r["deck"], r["index"]) in K.copies:
            c.setdefault("copies", []).append(r)
    by_title = collections.defaultdict(list)
    plan["copies"] = []   # 덱 안에서 복제해 고친 장 → 새 슬라이드 (알림용: 덱, 번호, 복제한 원본의 ID)
    for c in contents.values():
        if c.get("copies") and not c["known"]:   # 제목이 같아도 원본의 계보에 잇지 않고 별개의 새 슬라이드로 등록한다
            plan["new_slides"].append([rev_spec(c)])
            plan["copies"] += [{"deck": r["deck"], "index": r["index"], "sid": r["tags"].get("SLIDE_ID"), "title": r["title"]} for r in c["copies"]]
            continue
        first = min(c["rows"], key=lambda r: (r["date"], r["mtime"], r["deck"], r["index"]))
        last = max(c["rows"], key=lambda r: (r["date"], r["deck"], -r["index"]))
        c.update(first=first["date"], first_mtime=first["mtime"], text=last["text"], pos=last["index"] / last["n"],
                 title=" ".join(last["title"].split()))
        by_title[c["title"]].append(c)

    new_revs = collections.defaultdict(list)
    for title, items in by_title.items():
        if all(c["known"] for c in items):
            continue
        chains = [[c] for c in items] if not title or title.startswith("(제목없음)") else link_contents(items)
        for chain in chains:
            cur, pending = None, []      # cur: 이어 붙이고 있는 기존 슬라이드 (ID, Rev)
            for c in chain:
                if c["known"]:
                    if pending:          # 등록된 Rev 보다 앞선 옛 변형들 → 별개 슬라이드
                        plan["new_slides"].append([rev_spec(m) for m in pending])
                        pending = []
                    cur = c["known"]
                elif cur and cur[0] in promoted_now and cur[1] == K.current[cur[0]] and not pending:
                    continue   # 이번 스캔에서 덱의 수정이 먼저 그다음 번호를 받는다. 번호가 겹치지 않게 다음 스캔에서 올린다
                elif cur and cur[1] == K.current[cur[0]] and not pending:
                    spec = rev_spec(c)   # 최신 Rev 다음에 나온 새 내용 → 그 슬라이드의 새 Rev
                    new_revs[cur[0]].append(spec)
                    cur = (cur[0], cur[1] + 1)
                    K.add(cur[0], cur[1], spec["h_full"], spec["h_text"])
                else:
                    pending.append(c)
            if pending:
                plan["new_slides"].append([rev_spec(m) for m in pending])
    plan["new_revs"] = [{"sid": sid, "revs": revs} for sid, revs in new_revs.items()]
    plan["new_slides"].sort(key=lambda revs: (revs[-1]["prefix"], revs[0]["first_seen"], revs[0]["deck"], revs[0]["index"]))

    # 3) 작업 중인 덱에 태그를 적어야 하는 것 (등록이 끝난 뒤의 상태를 미리 계산)
    retag = collections.Counter()
    for r in order:
        if r["updatable"] and not K.skip(r) and r["deck"] not in open_decks:
            u = classify(r, K)
            if u is None or (u["retag"] and u["state"] in ("최신", "구버전")):
                retag[r["deck"]] += 1
    plan["retag"] = dict(retag)

    # 4) 지난 스캔에는 있었는데 지금은 파일이 없어진 덱 → 그 덱에서만 쓰이던 슬라이드는 라이브러리에서 완전히 삭제한다.
    #    파일이 실제로 없을 때만 해당한다. 온라인 전용이거나 읽지 못해 건너뛴 파일, 스캔 폴더 자체가 안 보이는 경우는 건드리지 않는다
    roots = [Path(f) for f in cfg["scan_folders"] if Path(f).is_dir()]
    moved = skipped_names(skipped)   # 같은 이름의 파일이 건너뛴 것 가운데 있으면 지운 것이 아니라 옮긴 것으로 본다
    gone = {p for (p,) in db.execute("SELECT path FROM decks")
            if p not in scanned and Path(p).name.lower() not in moved and not Path(p).exists() and any(Path(p).is_relative_to(f) for f in roots)}
    if gone:
        used_now = {u["sid"] for u in (classify(r, K) for r in order) if u} | {sid for _, sid, _ in held}
        where = collections.defaultdict(set)
        for sid, path in db.execute("SELECT slide_id, deck_path FROM usages"):
            where[sid].add(path)
        plan["gone_decks"] = sorted(gone)
        plan["purge"] = sorted(sid for sid, paths in where.items() if paths <= gone and sid not in used_now)

    # 5) 쓰는 덱이 없는 Rev → 제외 보관으로 옮긴다. 여기서는 등록·개정이 끝난 뒤의 상태를 미리 어림한 것이고,
    #    실제로 뺄 것은 run 이 등록을 마친 뒤 대장에서 다시 계산한다 (tidy_revisions)
    used = {(u["sid"], u["rev"]) for u in (classify(r, K) for r in order) if u}
    used |= {(sid, rev) for _, sid, rev in held}
    plan["tidy"], plan["tidy_held"] = unused_revisions(cfg, db, used)

    plan["files"] = (len(plan["promote"]) + sum(len(x) for x in plan["new_slides"]) + sum(len(x["revs"]) for x in plan["new_revs"])
                     + len(plan["checkin"]))
    plan["minutes"] = (max(1, round((plan["files"] + len(plan["tidy"]) / 3) / SLIDES_PER_MINUTE + len(retag) * 0.3))
                       if plan["files"] or retag or plan["tidy"] else 0)
    return plan


def describe(cfg, plan):
    """계획을 사람이 읽는 글로."""
    lines = [tr("스캔: 덱 {0}개, 슬라이드 {1}장").format(plan['decks'], plan['slides'])]
    if plan["purge"]:
        lines.append(tr("없어진 PPT 파일 {0}개에서만 쓰이던 슬라이드 {1}건을 라이브러리에서 완전히 삭제합니다").format(len(plan['gone_decks']), len(plan['purge'])))
    if plan["restore"]:
        lines.append(tr("스캔 폴더를 뺄 때 제외했던 슬라이드 {0}건이 다시 스캔 범위에 들어와 되살립니다 (원래 ID 그대로)").format(len(plan['restore'])))
    if plan["new_slides"]:
        n = sum(len(x) for x in plan["new_slides"])
        lines.append(tr("새로 등록할 슬라이드 {0}건").format(len(plan['new_slides'])) + (tr(" (이전 Rev 포함 파일 {n}개)").format(n=n) if n != len(plan["new_slides"]) else ""))
    if plan.get("copies"):
        lines.append(tr("   그중 덱 안에서 복제해 고친 장 {0}장 → 원본의 개정·충돌이 아니라 별개의 새 슬라이드로 등록").format(len(plan['copies'])))
        lines += [tr("      {0} #{1}  ({2} 을 복제)").format(sdb.short(cfg, c['deck']), c['index'], c['sid']) for c in plan["copies"][:10]]
    if plan["new_revs"]:
        lines.append(tr("기존 슬라이드의 새 Rev {0}건 (태그 없는 덱에서 찾음)").format(sum(len(x['revs']) for x in plan['new_revs'])))
    if plan.get("checkin"):
        lines.append(tr("라이브러리 원본을 직접 고친 슬라이드 {0}건 → 새 Rev").format(len(plan['checkin'])))
        lines.append("   " + ", ".join(plan["checkin"][:12]) + (" …" if len(plan["checkin"]) > 12 else ""))
    if plan["promote"]:
        lines.append(tr("덱에서 고친 슬라이드 {0}건 → 새 Rev").format(len(plan['promote'])))
        lines += [f"   {p['sid']}  r{p['rev']}{tr(' (덮어씀)') if p['collapse'] else ''}  ← {sdb.short(cfg, p['deck'])} #{p['index']}" for p in plan["promote"][:15]]
    if plan["retag"]:
        lines.append(tr("태그를 적을 작업 덱 {0}개 (슬라이드 {1}장, 덱은 먼저 백업)").format(len(plan['retag']), sum(plan['retag'].values())))
    if plan.get("tidy"):
        lines.append(tr("쓰는 덱이 없는 Rev 약 {0}개 → 제외 보관으로 옮김 ([제외한 슬라이드…]에서 되살릴 수 있음)").format(len(plan['tidy'])))
        lines.append("   " + ", ".join(f"{sid} r{rev}" for sid, rev in plan["tidy"][:8]) + (" …" if len(plan["tidy"]) > 8 else ""))
    if plan.get("tidy_held"):
        lines.append(tr("쓰는 덱이 없는 Rev 가 {0}개인데, 덱이 쓰는 슬라이드가 절반도 안 되어 자동으로 정리하지 않습니다 (덱을 제대로 읽지 못했을 수 있습니다)").format(plan['tidy_held']))
    if plan["conflicts"]:
        lines.append(tr("자동으로 정할 수 없는 것 {0}건 (현황 탭에서 '충돌'로 표시)").format(len(plan['conflicts'])))
        lines += [f"   {c['sid']}  {sdb.short(cfg, c['deck'])} #{c['index']}: {c['why']}" for c in plan["conflicts"][:10]]
    busy = set(plan["retag"]) | {s["src_deck"] for revs in plan["new_slides"] for s in revs} | {p["src_deck"] for p in plan["promote"]} \
        | {s["src_deck"] for x in plan["new_revs"] for s in x["revs"]}
    live = [d for d in plan.get("live_decks") or [] if d in busy]
    if live:
        lines.append(tr("PowerPoint 에 열려 있는 덱 (닫지 않아도 됩니다. 지금 화면의 내용으로 읽고, 태그는 열린 문서에 적습니다 — 저장은 PowerPoint 가 합니다): ")
                     + ", ".join(Path(d).name for d in live))
    if plan["skipped_open"]:
        lines.append(tr("다른 곳에서 열려 있어 이번에는 건너뛰는 덱: ") + ", ".join(Path(d).name for d in plan["skipped_open"]))
    if plan["minutes"]:
        lines.append(tr("예상 시간: 약 {0}분 (원본 파일 {1}개 변환, 10장에 약 1분)").format(plan['minutes'], plan['files']))
    elif not plan["restore"] and not plan["purge"]:
        lines.append(tr("새로 등록하거나 고칠 것이 없습니다."))
    return "\n".join(lines)


# ---------- 실행 ----------

def reduce_deck(app, copy, keep):
    """큰 덱의 복사본에서 필요한 슬라이드만 남긴다. 반환: {원래 번호: 줄인 파일에서의 번호}"""
    small = copy.with_name("sync_small.pptx")
    small.unlink(missing_ok=True)
    pres = app.Presentations.Open(str(copy), -1, 0, 0)
    try:
        for i in range(pres.Slides.Count, 0, -1):
            if i not in keep:
                pres.Slides(i).Delete()
        pres.SaveAs(str(small))
    finally:
        pres.Close()
    shutil.move(small, copy)
    return {index: n for n, index in enumerate(keep, start=1)}


def history_file(lib, sid, rev):
    return lib / "slides" / "_history" / f"{sid}_r{rev}.pptx"


def wip_file(lib, sid, rev):
    """변환한 파일을 잠시 두는 곳. 한 슬라이드의 파일이 모두 만들어지면 라이브러리의 제자리로 옮긴다.

    반드시 OneDrive 밖(로컬 임시 폴더)이어야 한다. PowerPoint 가 OneDrive 폴더에 저장한 파일을 곧바로 다른 곳으로 옮기면,
    OneDrive 가 원래 자리에 클라우드 사본을 되살려 파일이 두 벌이 된다 (실제로 464개가 그렇게 남았었다).
    """
    return ri.TMP / "wip" / f"{sid}_r{rev}.pptx"


def strip_embedded_fonts(path):
    """덱에 포함된 글꼴을 뺀다(임시 복사본에만 쓴다). 반환: 뺐는가

    '편집이 제한된 글꼴'이 포함된 덱은 PowerPoint 가 수정을 막아("Presentation cannot be modified") 슬라이드를 뽑을 수 없다.
    """
    rels_name = "ppt/_rels/presentation.xml.rels"
    with zipfile.ZipFile(path) as z:
        pres = z.read("ppt/presentation.xml").decode("utf-8")
        if "embeddedFontLst" not in pres:
            return False
        pres = re.sub(r"<p:embeddedFontLst>.*?</p:embeddedFontLst>|<p:embeddedFontLst\s*/>", "", pres, flags=re.S)
        pres = re.sub(r'\s(?:embedTrueTypeFonts|saveSubsetFonts)="[^"]*"', "", pres)
        rels = re.sub(r'<Relationship [^>]*relationships/font"[^>]*/>', "", z.read(rels_name).decode("utf-8"))
        out = path.with_name(path.stem + "_nofont" + path.suffix)
        with zipfile.ZipFile(out, "w") as w:
            for item in z.infolist():
                if item.filename.startswith("ppt/fonts/"):
                    continue
                data = {"ppt/presentation.xml": pres.encode("utf-8"), rels_name: rels.encode("utf-8")}.get(item.filename)
                w.writestr(item, z.read(item.filename) if data is None else data)
    shutil.move(str(out), str(path))
    return True


def write_tags_xml(path, tag_plan):
    """PowerPoint 없이 파일(ZIP/XML)에 직접 슬라이드 태그를 적는다 (임시 복사본에만 쓴다). tag_plan: {슬라이드 번호: {태그: 값}}

    '편집이 제한된 글꼴'이 포함된 덱은 PowerPoint 가 수정을 막아 태그를 적을 수 없다. 글꼴을 빼면 덱이 달라지므로,
    그런 덱에는 태그가 든 부분(ppt/tags/tagN.xml)만 직접 더한다. 슬라이드의 내용과 글꼴은 건드리지 않는다.
    """
    import posixpath
    pkg = "http://schemas.openxmlformats.org/package/2006/relationships"
    types_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
    tag_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags"
    tag_content = "application/vnd.openxmlformats-officedocument.presentationml.tags+xml"
    p_ns = NS["p"]
    xml = lambda root: etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    path = Path(path)
    out = path.with_name(path.stem + "_tags" + path.suffix)
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        pres_rels = _rels(z, "ppt/presentation.xml")
        parts = [pres_rels[s.get(R_ID)] for s in etree.fromstring(z.read("ppt/presentation.xml")).iterfind("p:sldIdLst/p:sldId", NS)]
        types = etree.fromstring(z.read("[Content_Types].xml"))
        last = max([int(m.group(1)) for n in names if (m := re.fullmatch(r"ppt/tags/tag(\d+)\.xml", n))] + [0])
        changed = {}
        for index, tags in tag_plan.items():
            part = parts[index - 1]
            slide = etree.fromstring(z.read(part))
            common = slide.find("p:cSld", NS)
            holder = common.find("p:custDataLst", NS)
            ref = holder.find("p:tags", NS) if holder is not None else None
            tag_part = _rels(z, part).get(ref.get(R_ID)) if ref is not None else None
            if tag_part in names:   # 이미 태그가 있는 슬라이드: 그 목록에 더하거나 값을 바꾼다
                lst = etree.fromstring(changed.get(tag_part) or z.read(tag_part))
            else:
                last += 1
                tag_part = f"ppt/tags/tag{last}.xml"
                lst = etree.Element(f"{{{p_ns}}}tagLst", nsmap={"a": NS["a"], "r": NS["r"], "p": p_ns})
                folder, name = posixpath.split(part)
                rels_part = posixpath.join(folder, "_rels", name + ".rels")
                rels = etree.fromstring(z.read(rels_part)) if rels_part in names else etree.Element(f"{{{pkg}}}Relationships", nsmap={None: pkg})
                used = {r.get("Id") for r in rels}
                rid = next(f"rId{k}" for k in range(1, 10 ** 6) if f"rId{k}" not in used)
                etree.SubElement(rels, f"{{{pkg}}}Relationship", Id=rid, Type=tag_type, Target=f"../tags/tag{last}.xml")
                if holder is None:   # 자리: p:spTree 바로 다음
                    holder = etree.Element(f"{{{p_ns}}}custDataLst")
                    common.find("p:spTree", NS).addnext(holder)
                if ref is not None:
                    holder.remove(ref)   # 가리키는 파일이 없는 참조
                etree.SubElement(holder, f"{{{p_ns}}}tags").set(R_ID, rid)
                etree.SubElement(types, f"{{{types_ns}}}Override", PartName="/" + tag_part, ContentType=tag_content)
                changed[part], changed[rels_part] = xml(slide), xml(rels)
            for k, v in tags.items():
                old = next((t for t in lst.iterfind("p:tag", NS) if (t.get("name") or "").upper() == k.upper()), None)
                (old if old is not None else etree.SubElement(lst, f"{{{p_ns}}}tag", name=k.upper())).set("val", str(v))
            changed[tag_part] = xml(lst)
        changed["[Content_Types].xml"] = xml(types)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as w:
            for item in z.infolist():
                data = changed.pop(item.filename, None)
                w.writestr(item, z.read(item.filename) if data is None else data)
            for name, data in changed.items():   # 새로 생긴 부분
                w.writestr(name, data)
    shutil.move(str(out), str(path))


def explain(e):
    """오류를 사람이 읽을 수 있는 한 줄로."""
    info = getattr(e, "excepinfo", None)
    text = (info[2] if info and info[2] else str(e)).strip()
    if "cannot be modified" in text:
        return tr("PowerPoint 가 이 덱의 수정을 막고 있습니다 (편집이 제한된 글꼴이나 보호 설정)")
    return text[:120]


def extracted(path, spec):
    """뽑아 놓은 파일이 계획한 슬라이드가 맞는지 본다.

    반환: None = 아니다(파일이 없거나 다른 내용) / () = 해시까지 같다 / (전체 해시, 텍스트 해시) = 글은 같은데 해시가 다르다.
    마지막 경우는 PowerPoint 가 저장하면서 깨진 그림을 버리는 것처럼 내용을 조금 바꾼 것이다. 그 해시를 별칭으로 적어 둔다.
    """
    try:
        s = scan_slides(path)
    except Exception:
        return None
    if len(s) != 1:
        return None
    got = (s[0]["h_full"], s[0]["h_text"])
    if got == (spec["h_full"], spec["h_text"]):
        return ()
    same_text = " ".join(s[0]["text"].split()) == " ".join(spec.get("src_text", spec["text"]).split())
    return got if same_text else None


def commit(cfg, db, lib, owner):
    """한 슬라이드의 원본 파일이 모두 만들어졌을 때 제자리에 놓고 대장에 기록한다.

    현재본은 slides/ 에만 둔다 (이력 폴더에 사본을 두지 않는다). 새 Rev 가 생기면 그때까지의 현재본을 _history 로 옮긴다.
    중간에 실패하면(디스크가 가득 참 등) 파일과 대장을 모두 앞의 상태로 돌려놓고 오류를 낸다.
    """
    files = sl.Moves(lib, db)
    try:
        commit_files(cfg, db, lib, owner, files.move)
        files.confirm(db)
        db.commit()
    except BaseException as e:
        db.rollback()
        stuck = files.undo()
        if stuck:
            raise RuntimeError(f"{explain(e)}. {stuck}")
        raise
    files.finish()


def commit_files(cfg, db, lib, owner, put):
    """commit 의 알맹이. put(지금 자리, 새 자리): 파일을 옮긴다."""
    sid, kind = owner["sid"], owner["kind"]
    jobs = sorted(owner["jobs"], key=lambda j: j["rev"])
    last = jobs[-1]
    main = lib / "slides" / f"{sid}.pptx"

    if kind == "new":
        spec = last["spec"]
        db.execute("INSERT INTO slides (slide_id, prefix, seq, title, current_rev, lib_id, file, thumb, created_at, category, text) "
                   "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                   (sid, owner["prefix"], owner["seq"], spec["title"], last["rev"], cfg["lib_id"], f"slides/{sid}.pptx",
                    f"thumbs/{sid}.png", sdb.now(), spec.get("category") or owner["prefix"], spec["text"].lower()))
    else:
        old = db.execute("SELECT current_rev FROM slides WHERE slide_id = ?", (sid,)).fetchone()[0]
        if old != last["rev"]:     # 같은 Rev 를 덮어쓰는 개정이면 이전 내용은 보관하지 않는다
            if main.exists():
                put(main, history_file(lib, sid, old))
            kept = history_file(lib, sid, old)
            db.execute("UPDATE revisions SET file = ? WHERE slide_id = ? AND rev = ?",
                       (f"slides/_history/{kept.name}" if kept.exists() else None, sid, old))
        db.execute("UPDATE slides SET current_rev = ?, title = ?, text = ?, size = NULL WHERE slide_id = ?",
                   (last["rev"], last["spec"]["title"], last["spec"]["text"].lower(), sid))
    for j in jobs[:-1]:
        put(j["out"], history_file(lib, sid, j["rev"]))
    put(last["out"], main)
    for j in jobs:
        s = j["spec"]
        row = (sid, j["rev"], s["h_full"], s["h_text"], s["first_seen"], s["deck"], s["index"],
               f"slides/{sid}.pptx" if j is last else f"slides/_history/{sid}_r{j['rev']}.pptx", owner["note"])
        db.execute("INSERT OR REPLACE INTO revisions VALUES (?,?,?,?,?,?,?,?,?)", row)   # 덮어쓰는 개정이면 같은 Rev 를 바꾼다
        db.execute("DELETE FROM rev_alias WHERE slide_id = ? AND rev = ?", (sid, j["rev"]))
        if j.get("state"):   # 라이브러리 파일의 해시가 덱에 있을 때와 다르다 → 별칭으로 적는다
            db.execute("INSERT OR REPLACE INTO rev_alias VALUES (?,?,?,?)", (*j["state"], sid, j["rev"]))
    sdb.log(db, {"new": "등록", "revs": "개정", "promote": "개정"}[kind], slide_id=sid, deck_path=last["spec"]["deck"],
            detail=f"Rev {last['rev']} ({owner['note']})")


def verify_retag(path, before, tags):
    """태그를 적은 뒤 덱이 그대로인지 확인한다. before: 적기 전의 scan_slides 결과. 문제가 있으면 그 설명을 돌려준다.

    PowerPoint 가 저장하면서 깨진 그림을 버리는 슬라이드는 해시가 바뀌므로, 그런 슬라이드는 글이 같으면 받아들인다.
    """
    after = None
    for attempt in range(20):   # OneDrive·PowerPoint 가 저장 직후 파일을 한동안 잡고 있을 수 있다
        try:
            after = scan_slides(path)
            break
        except Exception:
            time.sleep(2)
    if after is None:
        return tr("저장한 덱을 읽을 수 없음")
    if len(after) != len(before):
        return tr("슬라이드 수가 달라짐: {0} → {1}").format(len(before), len(after))
    for b, a in zip(before, after):
        if (b["h_full"], b["h_text"]) != (a["h_full"], a["h_text"]) and " ".join(b["text"].split()) != " ".join(a["text"].split()):
            return tr("{0}번 슬라이드 내용이 달라짐").format(a['index'])
        want = tags.get(a["index"])
        if want is None and a["tags"] != b["tags"]:
            return tr("{0}번: 대상이 아닌 슬라이드의 태그가 바뀜").format(a['index'])
        if want is not None and any(a["tags"].get(k) != v for k, v in want.items()):
            return tr("{0}번: 태그가 계획과 다름").format(a['index'])
    return None


def retag_decks(cfg, db, lib, app, tick=None, cancelled=None, force=None):
    """교체 대상 폴더의 덱에서, 등록된 슬라이드인데 태그가 없거나 낡은 것에 태그를 적는다. 반환: (적은 덱 수, 문제 목록)

    force: {덱: {슬라이드 번호: (태그, 텍스트 해시)}} 판별과 상관없이 꼭 적을 태그. 사용자가 고른 덱이므로 교체 대상 폴더 밖이어도 적는다
    (내용 해시가 같은 채로 새 Rev 를 올린 경우, 그 덱의 슬라이드가 새 Rev 임은 태그로만 알 수 있다).
    """
    rows, _ = load_rows(cfg, db)
    K = Known(db)
    K.mark_copies(rows)
    import slidelib_ppt   # 서로 불러 쓰는 모듈이라 여기서 가져온다
    plans = collections.defaultdict(dict)
    uids = collections.defaultdict(dict)   # 덱 → {번호: 슬라이드 고유 번호}. 열린 문서에서는 번호 대신 이것으로 장을 찾는다
    texts = collections.defaultdict(dict)  # 덱 → {번호: 텍스트 해시}. 태그를 정한 뒤 장이 바뀌었는지 본다
    for r in rows:
        uids[r["deck"]][r["index"]] = r.get("uid")
        texts[r["deck"]][r["index"]] = r["h_text"]
        if not r["updatable"]:
            continue
        u = classify(r, K)
        if u and u["retag"] and u["state"] in ("최신", "구버전"):
            plans[r["deck"]][r["index"]] = (sl.tags_for(cfg, u["sid"], u["rev"], r["h_full"], r["h_text"]), r["h_text"])
    for deck, items in (force or {}).items():
        plans[deck].update(items)
    stamp = time.strftime("%Y%m%d_%H%M%S")
    done, problems = 0, []
    opened = sl.open_in_powerpoint()   # 열려 있는 덱의 파일에 적으면 PowerPoint 가 나중에 옛 내용으로 덮어써 태그가 되돌아간다
    for deck, plan in plans.items():
        if cancelled and cancelled():
            break
        f = Path(deck)
        try:
            app = ri.live_app(app)
            pres = slidelib_ppt.find_live(f, slidelib_ppt.live_decks(app))
            if pres is not None:   # 이 PowerPoint 에 열려 있는 덱: 파일이 아니라 열린 문서에 직접 적는다 (저장은 PowerPoint 가 한다)
                if any(texts[deck].get(i) != h for i, (_, h) in plan.items()):
                    problems.append((sdb.short(cfg, deck), tr("스캔하는 사이에 덱이 바뀌어 태그를 적지 않음")))
                    continue
                try:
                    n = slidelib_ppt.write_live_tags(app, pres, {i: t for i, (t, _) in plan.items()}, uids[deck])
                except Exception as e:
                    problems.append((sdb.short(cfg, deck), tr("열린 문서에 태그를 적지 못했습니다 (다음 스캔에서 다시 적습니다): ") + explain(e)))
                    continue
                sdb.log(db, "태그 기록", deck_path=deck, detail=tr("{n}장, PowerPoint 에 열린 문서에 기록 (저장은 PowerPoint 가)").format(n=n))
                db.commit()
                done += 1
                continue
            if sl.is_open(f, opened):
                problems.append((sdb.short(cfg, deck), tr("다른 곳에서 열려 있어 태그를 적지 못함")))
                continue
            # 임시 복사본에 태그를 적고 확인한 뒤 원본에 덮어쓴다. 실패하면 원본은 그대로다
            tmp, seen = sl.working_copy(f)
            before = scan_slides(tmp)
            if any(i > len(before) or before[i - 1]["h_text"] != h for i, (_, h) in plan.items()):
                problems.append((sdb.short(cfg, deck), tr("스캔하는 사이에 덱이 바뀌어 태그를 적지 않음")))
                continue
            tags = {i: t for i, (t, _) in plan.items()}
            app = ri.live_app(app)
            direct = ""
            try:
                ri.write_tags(app, tmp, tags)
            except Exception as e:
                if "cannot be modified" not in str(e):
                    raise
                # 편집이 제한된 글꼴이 든 덱: PowerPoint 는 수정을 막는다. 복사본을 다시 떠서 파일에 직접 적는다 (확인은 아래에서 똑같이 한다)
                tmp, seen = sl.working_copy(f)
                write_tags_xml(tmp, tags)
                direct = tr(", PowerPoint 가 수정을 막는 덱이라 파일에 직접 기록")
            err = verify_retag(tmp, before, tags)
            if err:
                problems.append((sdb.short(cfg, deck), tr("태그를 적지 않았습니다. 덱은 그대로입니다: {err}").format(err=err)))
                continue
            bak = sl.put_back(lib, tmp, f, stamp, seen)
            sdb.log(db, "태그 기록", deck_path=deck, detail=tr("{0}장, 백업 {bak}{direct}").format(len(tags), bak=bak, direct=direct))
            db.commit()
            done += 1
        except Exception as e:
            problems.append((sdb.short(cfg, deck), tr("태그를 적지 못했습니다. 덱은 그대로입니다: ") + sl.why(e)))
        finally:
            if tick:
                tick(tr("태그 기록: {0}").format(f.name))
    return done, problems


def run(cfg, db, plan, progress=None, cancelled=None):
    """계획을 실행한다. progress(끝난 수, 전체, 설명), cancelled() → True 면 지금 하던 것까지만 하고 멈춘다.

    슬라이드 하나의 파일이 다 만들어질 때마다 대장에 기록하므로, 중간에 멈춰도 다음 스캔에서 나머지를 이어서 한다.
    """
    lib = Path(cfg["library_root"])
    sl.require_ready(db, lib)   # 앞서 끊긴 일이 있으면 먼저 마무리한다
    (ri.TMP / "wip").mkdir(parents=True, exist_ok=True)
    if plan.get("restore"):   # 먼저 되살린다. 번호 매기기와 판별이 그 뒤의 대장을 기준으로 해야 한다
        sl.restore(cfg, db, lib, plan["restore"], True)
    purged = [sid for sid in plan.get("purge") or [] if db.execute("SELECT 1 FROM slides WHERE slide_id = ?", (sid,)).fetchone()]
    if purged:   # 없어진 덱에서만 쓰이던 슬라이드: 보관하지 않고 지운다. 내용을 기억하지는 않으므로 같은 내용이 다시 나타나면 새로 등록된다
        purged = sl.remove(cfg, db, lib, purged, True, "deck")
        if purged:
            sl.purge(db, lib, purged)
    total = plan["files"] + len(plan["retag"]) + len(plan.get("tidy") or [])
    state = {"done": 0}

    def tick(label):
        state["done"] += 1
        if progress:
            progress(state["done"], total, label)

    def stop():
        return bool(cancelled and cancelled())

    checked = 0
    if plan.get("checkin"):
        refresh_usages(cfg, db)   # 이전 Rev 를 보관하려면 그 Rev 가 지금 어느 덱 몇 번에 있는지 알아야 한다
        checked = sl.checkin(cfg, db, lib, plan["checkin"], tr("원본 파일을 직접 수정"), True, refresh=False)
        for sid in plan["checkin"]:
            tick(tr("라이브러리 원본 반영: {sid}").format(sid=sid))

    owners = []
    seq = collections.Counter({p: n for p, n in db.execute(
        "SELECT prefix, MAX(seq) FROM (SELECT prefix, seq FROM slides UNION ALL SELECT prefix, seq FROM removed) GROUP BY prefix")})
    for revs in plan["new_slides"]:
        prefix = revs[-1]["prefix"]
        seq[prefix] += 1
        sid = cfg["id_format"].format(prefix=prefix, seq=seq[prefix])
        owners.append({"kind": "new", "sid": sid, "prefix": prefix, "seq": seq[prefix], "note": tr("스캔 시 자동 등록"),
                       "jobs": [{"rev": i, "spec": s} for i, s in enumerate(revs, start=1)]})
    for x in plan["new_revs"]:
        base = db.execute("SELECT current_rev FROM slides WHERE slide_id = ?", (x["sid"],)).fetchone()[0]
        owners.append({"kind": "revs", "sid": x["sid"], "note": tr("스캔 시 자동 개정 (태그 없는 덱)"),
                       "jobs": [{"rev": base + i, "spec": s} for i, s in enumerate(x["revs"], start=1)]})
    for p in plan["promote"]:
        owners.append({"kind": "promote", "sid": p["sid"], "note": p.get("note") or tr("덱에서 수정") + (tr(" (덮어씀)") if p["collapse"] else ""),
                       "jobs": [{"rev": p["rev"], "spec": p}]})

    by_deck = collections.defaultdict(list)
    (lib / "thumbs" / "_history").mkdir(parents=True, exist_ok=True)
    for o in owners:
        o["left"], o["failed"] = len(o["jobs"]), []
        top = max(j["rev"] for j in o["jobs"])
        collapse = any(j["spec"].get("collapse") for j in o["jobs"])
        if o["kind"] != "new" and not collapse:   # 곧 이전 Rev 가 될 지금의 그림을 남겨 둔다 (비교용)
            keep_thumb(db, lib, o["sid"])
        elif collapse:                            # 같은 Rev 를 덮어쓰는 개정: 그 번호로 남겨 둔 그림이 있으면 옛 내용이다
            rev_thumb(lib, o["sid"], top).unlink(missing_ok=True)
        for j in o["jobs"]:
            j.update(owner=o, out=wip_file(lib, o["sid"], j["rev"]),
                     thumb=lib / "thumbs" / f"{o['sid']}.png" if j["rev"] == top else rev_thumb(lib, o["sid"], j["rev"]),
                     tags=sl.tags_for(cfg, o["sid"], j["rev"], j["spec"]["h_full"], j["spec"]["h_text"]))
            by_deck[j["spec"]["src_deck"]].append(j)

    report = {"registered": 0, "revised": 0, "failed": [], "problems": [], "retagged": 0, "cancelled": False, "tidied": 0,
              "restored": len(plan.get("restore") or []), "purged": len(purged), "checked_in": checked, "unread": []}
    import slidelib_ppt   # 서로 불러 쓰는 모듈이라 여기서 가져온다
    ri.TMP.mkdir(parents=True, exist_ok=True)
    app, was_running = ri.start_app()
    try:
        for deck in sorted(by_deck, key=lambda d: (file_size(d), d)):   # 그 사이 없어진 덱은 아래에서 실패로 적고 나머지를 한다
            if stop():
                break
            jobs = sorted(by_deck[deck], key=lambda j: j["spec"]["src_index"])
            for j in jobs:
                j["state"] = extracted(j["out"], j["spec"]) if j["out"].exists() else None
            todo = [j for j in jobs if j["state"] is None or not (j["thumb"] is None or j["thumb"].exists())]
            position, broken = {j["spec"]["src_index"]: j["spec"]["src_index"] for j in todo}, None
            if todo:
                copy = ri.TMP / "sync_src.pptx"
                try:
                    app = ri.live_app(app)
                    pres = slidelib_ppt.find_live(Path(deck), slidelib_ppt.live_decks(app))
                    if pres is not None:   # 이 PowerPoint 에 열려 있는 덱: 열린 문서의 지금 상태에서 뽑는다 (파일은 직접 열 수 없다)
                        slidelib_ppt.snapshot(pres, copy)
                        ids = slide_uids(copy)   # 계획을 세운 뒤 장을 옮겼을 수 있으므로 고유 번호로 지금의 자리를 찾는다
                        for j in todo:
                            if j["spec"].get("src_uid") in ids:
                                position[j["spec"]["src_index"]] = ids.index(j["spec"]["src_uid"]) + 1
                    else:
                        shutil.copy2(deck, copy)   # 덱 원본은 열지 않는다
                    strip_embedded_fonts(copy)
                    if len(todo) > 1 and Path(deck).stat().st_size > BIG_DECK:
                        app = ri.live_app(app)
                        small = reduce_deck(app, copy, sorted(set(position.values())))
                        position = {k: small[v] for k, v in position.items()}
                except Exception as e:
                    broken = explain(e)
            for j in jobs:
                o = j["owner"]
                if stop():
                    break
                if j in todo:
                    try:
                        if broken:
                            raise RuntimeError(broken)
                        app = ri.live_app(app)
                        ri.extract_slide(app, copy, position[j["spec"]["src_index"]], j["out"], tags=j["tags"], thumb=j["thumb"])
                        j["state"] = extracted(j["out"], j["spec"])
                        if j["state"] is None:
                            raise RuntimeError(tr("뽑은 내용이 스캔한 것과 다름"))
                    except Exception as e:
                        j["out"].unlink(missing_ok=True)
                        o["failed"].append(explain(e))
                o["left"] -= 1
                tick(f"{Path(deck).name}  #{j['spec']['src_index']}  →  {o['sid']}")
                if o["left"] == 0:
                    if o["failed"]:
                        report["failed"].append((o["sid"], o["failed"]))
                    else:
                        try:
                            commit(cfg, db, lib, o)
                        except Exception as e:   # 한 슬라이드를 놓지 못해도(파일이 잠김 등) 나머지는 한다
                            report["failed"].append((o["sid"], [explain(e)]))
                            continue
                        report["registered" if o["kind"] == "new" else "revised"] += 1
        report["cancelled"] = stop()
        if not report["cancelled"] and not report["failed"]:
            for leftover in (ri.TMP / "wip").glob("*.pptx"):   # 앞선 실행이 남긴 임시 파일
                leftover.unlink()
        if not report["cancelled"]:
            report["retagged"], report["problems"] = retag_decks(cfg, db, lib, app, tick, cancelled, plan.get("force_tags"))
        if plan.get("tidy") and not stop() and not report["failed"]:   # 등록·개정·태그 기록이 끝난 지금의 사용처로 다시 계산해서 뺀다
            refresh_usages(cfg, db)
            report["tidied"], more = tidy_revisions(cfg, db, lib, app, tick, cancelled)
            report["problems"] += more
    finally:
        ri.stop_app(app, was_running)
    report["unread"] = refresh_usages(cfg, db)
    if not sdb.export_where_used(db, lib / tr("사용처.xlsx")):
        report["problems"].append((tr("사용처.xlsx"), tr(sl.EXPORT_BUSY)))
    return report


def file_size(path):
    try:
        return Path(path).stat().st_size
    except OSError:
        return 0


def summarize(report):
    lines = [tr("새로 등록 {0}건, 개정 {1}건, 태그를 적은 덱 {2}개").format(report['registered'], report['revised'], report['retagged'])
             + (tr(", 되살림 {0}건").format(report['restored']) if report.get("restored") else "")
             + (tr(", 없어진 파일의 슬라이드 완전 삭제 {0}건").format(report['purged']) if report.get("purged") else "")
             + (tr(", 라이브러리 원본 수정 반영 {0}건").format(report['checked_in']) if report.get("checked_in") else "")]
    if report.get("tidied"):
        lines.append(tr("쓰는 덱이 없는 Rev {0}개를 제외 보관으로 옮겼습니다 ([제외한 슬라이드…]에서 되살릴 수 있습니다)").format(report['tidied']))
    if report["cancelled"]:
        lines.append(tr("중간에 멈췄습니다. 나머지는 다음 스캔에서 이어서 합니다."))
    if report["failed"]:
        why = collections.Counter(w[0] for _, w in report["failed"])
        lines.append(tr("실패 {0}건 (다음 스캔에서 다시 시도)").format(len(report['failed'])))
        lines += [tr("   {n}건: {text}").format(n=n, text=text) for text, n in why.most_common(5)]
    lines += [f"{deck}: {why}" for deck, why in report["problems"]]
    # 건너뛴 파일은 (짧은 경로, 까닭, 전체 경로) 셋이다. OneDrive 에만 있는 것은 고장이 아니므로 따로 센다
    unread = [(deck, why) for deck, why, *_ in report.get("unread") or [] if why != ONLINE]
    cloud = sum(1 for _, why, *_ in report.get("unread") or [] if why == ONLINE)
    if unread:
        lines.append(tr("읽지 못한 파일 (다음 스캔에서 다시 읽습니다):"))
        lines += [f"   {deck}: {why}" for deck, why in unread[:8]]
    if cloud:
        lines.append(tr("OneDrive 에만 있어 읽지 않은 PPT {cloud}개 (왼쪽 트리의 ☁ 에서 이 PC 로 받으면 읽습니다)").format(cloud=cloud))
    return "\n".join(lines)


# ---------- 사용자가 정하는 것: 충돌 처리, Rev 분리 ----------

def resolve(cfg, db, deck, index, mode, progress=None):
    """충돌(구버전을 고친 것 등)인 덱의 슬라이드를 사용자가 정한 대로 처리한다.

    mode = "new_rev": 지금 최신 Rev 위에 새 Rev 로 올린다 / "new_id": 별개의 새 슬라이드로 등록한다
    """
    rows, _ = load_rows(cfg, db)
    row = next((r for r in rows if r["deck"] == deck and r["index"] == index), None)
    K = Known(db)
    K.mark_copies(rows)
    u = classify(row, K) if row else None
    if not u or u["state"] not in ("충돌", "로컬수정"):
        raise SystemExit(tr("이 슬라이드는 지금 충돌 상태가 아닙니다. 다시 스캔해 주세요."))
    if not row.get("live") and sl.is_open(Path(deck)):   # 이 PC 의 PowerPoint 에 열린 덱은 열린 문서에서 뽑고 적으므로 닫지 않아도 된다
        raise SystemExit(tr("덱이 다른 곳에서 열려 있거나 PowerPoint 가 응답하지 않습니다. 잠시 뒤 다시 해 주세요."))
    plan = {"promote": [], "conflicts": [], "new_slides": [], "new_revs": [], "retag": {deck: 1}, "files": 1}
    if mode == "new_rev":
        plan["promote"] = [{"sid": u["sid"], "rev": K.current[u["sid"]] + 1, "collapse": False, "h_full": row["h_full"],
                            "h_text": row["h_text"], "title": row["title"], "text": row["text"], "deck": deck, "index": index,
                            "src_deck": deck, "src_index": index, "src_uid": row.get("uid"),
                            "first_seen": datetime.date.today().isoformat()}]
    else:
        plan["new_slides"] = [[rev_spec({"rows": [row]})]]
    return run(cfg, db, plan, progress)


def detach_revision(cfg, db, lib, app, sid, rev):
    """split_revision 의 알맹이: sid 의 Rev 하나를 떼어 새 슬라이드(Rev 1)로 만들고 새 ID 를 돌려준다.

    PowerPoint(app)는 부른 쪽이 띄우고 끈다. 덱의 태그와 사용처는 건드리지 않는다 (여러 Rev 를 이어서 떼어 낼 때 한 번만 하도록).
    """
    revs = [r for (r,) in db.execute("SELECT rev FROM revisions WHERE slide_id = ? ORDER BY rev", (sid,))]
    if rev not in revs:
        raise SystemExit(tr("{sid} 에 Rev {rev} 가 없습니다.").format(sid=sid, rev=rev))
    if len(revs) < 2:
        raise SystemExit(tr("Rev 가 하나뿐인 슬라이드는 분리할 수 없습니다."))
    old_prefix, category, current = db.execute("SELECT prefix, category, current_rev FROM slides WHERE slide_id = ?", (sid,)).fetchone()
    prefix, category = sdb.with_defaults(dict(cfg))["id_prefix"], category or old_prefix   # 새 ID 는 프로그램이 매기고, 분류는 원래 슬라이드의 것
    main = lib / "slides" / f"{sid}.pptx"
    src = main if rev == current else history_file(lib, sid, rev)   # 현재본은 slides/ 에, 이전 Rev 는 _history 에 있다
    prev = max(r for r in revs if r != rev)
    if not src.exists():
        raise SystemExit(tr("이 Rev 의 파일이 보관되어 있지 않아 분리할 수 없습니다."))
    if rev == current and not history_file(lib, sid, prev).exists():
        raise SystemExit(tr("앞 Rev(r{prev})의 파일이 보관되어 있지 않아 최신 Rev 를 떼어 낼 수 없습니다.").format(prev=prev))
    h_full, h_text = db.execute("SELECT h_full, h_text FROM revisions WHERE slide_id = ? AND rev = ?", (sid, rev)).fetchone()
    seq = 1 + (db.execute("SELECT MAX(seq) FROM (SELECT prefix, seq FROM slides UNION ALL SELECT prefix, seq FROM removed) WHERE prefix = ?",
                          (prefix,)).fetchone()[0] or 0)
    new = cfg["id_format"].format(prefix=prefix, seq=seq)
    out = lib / "slides" / f"{new}.pptx"
    files = sl.Moves(lib, db)
    try:
        # 떼어 낸 Rev 의 파일이 새 슬라이드의 현재본이 된다. 아래에서 태그를 고쳐 저장하므로 사본을 쓰고, 원래 파일은 끝날 때까지 비켜 둔다
        files.making(out)
        shutil.copy2(src, out)
        files.drop(src)
        pres = app.Presentations.Open(str(out), 0, 0, 0)   # 태그를 새 ID 로 바꾸고 썸네일을 만든다
        try:
            for k, v in sl.tags_for(cfg, new, 1, h_full, h_text).items():
                pres.Slides(1).Tags.Add(k, v)
            pres.Slides(1).Export(str(lib / "thumbs" / f"{new}.png"), "PNG", 640, 360)
            pres.Save()
        finally:
            pres.Close()
        info = scan_slides(out)[0]
        db.execute("INSERT INTO slides (slide_id, prefix, seq, title, current_rev, lib_id, file, thumb, created_at, category, text) "
                   "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                   (new, prefix, seq, info["title"], 1, cfg["lib_id"], f"slides/{new}.pptx", f"thumbs/{new}.png", sdb.now(),
                    category, info["text"].lower()))
        db.execute("UPDATE revisions SET slide_id = ?, rev = 1, file = ?, note = ? WHERE slide_id = ? AND rev = ?",
                   (new, f"slides/{new}.pptx", tr("{sid} r{rev} 에서 분리").format(sid=sid, rev=rev), sid, rev))
        db.execute("UPDATE rev_alias SET slide_id = ?, rev = 1 WHERE slide_id = ? AND rev = ?", (new, sid, rev))
        if rev == current:   # 최신 Rev 를 뗐으면 그 앞 Rev 가 다시 현재본
            files.move(history_file(lib, sid, prev), main)
            info = scan_slides(main)[0]
            db.execute("UPDATE slides SET current_rev = ?, title = ?, text = ?, size = NULL WHERE slide_id = ?", (prev, info["title"], info["text"].lower(), sid))
            db.execute("UPDATE revisions SET file = ? WHERE slide_id = ? AND rev = ?", (f"slides/{sid}.pptx", sid, prev))
            pres = app.Presentations.Open(str(main), -1, 0, 0)
            try:
                pres.Slides(1).Export(str(lib / "thumbs" / f"{sid}.png"), "PNG", 640, 360)
            finally:
                pres.Close()
        renumber_unread(db, {(sid, rev): (new, 1)})
        sdb.log(db, "분리", slide_id=new, detail=f"{sid} r{rev} → {new} r1")
        files.confirm(db)
        db.commit()
    except BaseException as e:   # 중간에 실패하면 대장을 되돌리고 옮긴 파일도 제자리에 둔다 (대장과 파일이 어긋나지 않게)
        db.rollback()
        stuck = files.undo()
        sl.unlink_quiet(lib / "thumbs" / f"{new}.png")
        if stuck:
            raise RuntimeError(f"{e}. {stuck}")
        raise
    files.finish()
    rev_thumb(lib, sid, rev).unlink(missing_ok=True)   # 떼어 낸 Rev 의 그림은 새 슬라이드의 썸네일로 새로 만들었다
    return new


def split_revision(cfg, db, sid, rev, retag=True):
    """슬라이드 sid 의 Rev 하나를 떼어 새 슬라이드(Rev 1)로 만든다. 반환: (새 ID, 덱 태그를 고치다 생긴 문제 목록)

    떼어 낸 것이 최신 Rev 였다면 원래 슬라이드는 그 앞 Rev 가 다시 최신이 된다.
    남은 Rev 의 번호는 다시 매기지 않는다 (덱의 태그에 적혀 있기 때문).
    retag=False 면 덱의 태그를 고쳐 적지 않는다 (떼어 낸 것을 바로 제외할 때: remove_revision).
    """
    lib = Path(cfg["library_root"])
    app, was_running = ri.start_app()
    try:
        new = detach_revision(cfg, db, lib, app, sid, rev)
        problems = retag_decks(cfg, db, lib, app)[1] if retag else []   # 작업 덱에서 그 Rev 를 쓰던 슬라이드의 태그를 새 ID 로 바꾼다
    finally:
        ri.stop_app(app, was_running)
    refresh_usages(cfg, db)
    sdb.export_where_used(db, lib / tr("사용처.xlsx"))
    return new, problems


def remove_revision(cfg, db, sid, rev):
    """슬라이드 sid 의 Rev 하나만 라이브러리에서 뺀다. 나머지 Rev 와 이력은 남는다. 반환: 그 Rev 를 보관한 ID

    그 Rev 를 새 ID 로 떼어 낸 뒤(split_revision) 그 ID 를 제외한다. 그래서 ID 를 통째로 뺀 것과 똑같이 _removed 폴더에 보관되고
    [제외한 슬라이드…]에서 되살릴 수 있다 (별개의 슬라이드로 돌아온다. 원래 슬라이드에 다시 붙이려면 합치기).
    뺀 것이 최신 Rev 였다면 그 앞 Rev 가 다시 최신이 된다. 덱은 건드리지 않는다.
    """
    lib = Path(cfg["library_root"])
    new, _ = split_revision(cfg, db, sid, rev, retag=False)
    h_text = db.execute("SELECT h_text FROM revisions WHERE slide_id = ?", (new,)).fetchone()[0]
    # 직접 뺀 내용은 스캔해도 다시 등록하지 않는다. 그런데 글·그림이 같은 Rev 가 라이브러리에 남아 있으면(서식만 고친 Rev)
    # 그 내용을 막을 수 없다: 막으면 남은 Rev 까지 등록 대상에서 빠진다. 그때는 내용을 기억하지 않는 까닭으로 뺀다
    shared = db.execute("SELECT 1 FROM revisions WHERE h_text = ? AND slide_id != ?", (h_text, new)).fetchone()
    sl.remove(cfg, db, lib, [new], True, reason="duplicate" if shared else "manual", action="Rev 제외", notes={new: tr("{sid} r{rev} 만 뺌").format(sid=sid, rev=rev)})
    if db.execute("SELECT 1 FROM slides WHERE slide_id = ?", (new,)).fetchone():   # 파일이 열려 있으면 remove 가 건너뛴다
        raise SystemExit(tr("{sid} 의 r{rev} 를 {new} 로 떼어 냈지만 제외하지는 못했습니다. 목록에서 {new} 를 골라 [라이브러리에서 제외]해 주세요.").format(sid=sid, rev=rev, new=new))
    db.execute("UPDATE removed SET title = ? || title WHERE slide_id = ?", (tr("[{sid} r{rev} 만 제외] ").format(sid=sid, rev=rev), new))   # 제외한 슬라이드 목록에서 어디서 뺀 것인지 보이게
    db.commit()
    refresh_usages(cfg, db)
    sdb.export_where_used(db, lib / tr("사용처.xlsx"))
    return new


# ---------- 쓰는 덱이 없는 Rev 정리 ----------

def skipped_names(skipped):
    """건너뛴 파일들의 이름 (소문자)."""
    return {Path(s[-1]).name.lower() for s in skipped or []}


def held_unread(cfg, db, read, skipped=None):
    """지금 읽지 못한 덱(OneDrive 에만 있음, 잠김 등)에 마지막으로 들어 있던 Rev: {(덱, ID, Rev)}. read: 이번에 읽은 덱들.

    스캔 폴더 안에 파일이 그대로 있는 덱, 그리고 스캔 폴더 자체가 안 보이는(드라이브가 안 붙음 등) 곳의 덱이 해당한다.
    스캔 폴더는 보이는데 파일이 없어진 덱과, 스캔 폴더에서 뺀 곳의 덱은 잊는다.
    다만 건너뛴 파일(skipped) 가운데 같은 이름이 있으면 옮겨진 것으로 보고 잊지 않는다 (옮긴 덱이 OneDrive 에만 있어 아직 못 읽음).
    """
    moved = skipped_names(skipped)
    roots = {Path(f): Path(f).is_dir() for f in cfg["scan_folders"]}
    alive = {}
    out = set()
    for deck, sid, rev in db.execute("SELECT deck_path, slide_id, rev FROM usages UNION SELECT deck_path, slide_id, rev FROM unread_usages"):
        if deck in read:
            continue
        if deck not in alive:
            seen = [ok for f, ok in roots.items() if Path(deck).is_relative_to(f)]
            alive[deck] = bool(seen) and (not all(seen) or Path(deck).exists() or Path(deck).name.lower() in moved)
        if alive[deck]:
            out.add((deck, sid, rev))
    return out


def unused_revisions(cfg, db, used=None):
    """쓰는 덱이 없는 Rev: (뺄 것 [(ID, Rev)] — ID 마다 높은 Rev 부터, 너무 많아 자동으로 하지 않은 수).

    used: 덱에 든 (ID, Rev) 들. 주지 않으면 대장의 사용처(usages)와 읽지 못한 덱의 기억(unread_usages)에서 읽는다.
    덱에서 고쳐 쓰는 장(충돌·로컬수정)의 바탕 Rev 도 쓰이는 것으로 친다. 다음은 빼지 않는다:
      - 어느 덱에도 없는 슬라이드의 최신 Rev (슬라이드 자체는 '오래 안 쓴 슬라이드' 규칙이 ID 단위로 다룬다)
      - 라이브러리 원본을 직접 고쳐 올린 최신 Rev (아직 덱에 넣지 않은 것)
      - 파일이 보관되어 있지 않은 Rev, 그리고 최신 Rev 를 빼면 최신이 될 Rev 의 파일이 없을 때의 최신 Rev
    """
    if not sdb.with_defaults(dict(cfg))["tidy_unused_revs"]:
        return [], 0
    lib = Path(cfg["library_root"])
    if used is None:
        used = set(db.execute("SELECT slide_id, rev FROM usages UNION SELECT slide_id, rev FROM unread_usages"))
    current = dict(db.execute("SELECT slide_id, current_rev FROM slides"))
    revs = collections.defaultdict(dict)   # ID → {Rev: 출처 덱}
    for sid, rev, src in db.execute("SELECT slide_id, rev, source_deck FROM revisions"):
        revs[sid][rev] = src
    out = []
    for sid, cur in sorted(current.items()):
        mine = revs.get(sid, {})
        keep = {r for r in mine if (sid, r) in used}
        if cur not in keep and (not keep or mine.get(cur) in (None, "", "라이브러리")):
            keep.add(cur)
        if cur not in keep and not all(history_file(lib, sid, r).exists() for r in mine if max(keep) <= r < cur):
            keep.add(cur)   # 최신을 빼면 그 아래 Rev 가 차례로 현재본이 되어야 하는데 파일이 없다
        out += [(sid, r) for r in sorted(mine, reverse=True)
                if r not in keep and (r == cur or history_file(lib, sid, r).exists())]
    # 덱이 쓰는 슬라이드가 절반도 안 되는데 뺄 것이 많으면 덱을 제대로 읽지 못한 것일 수 있다. 자동으로는 하지 않고 수만 알린다
    if len(out) > 50 and len({sid for sid, _ in used if sid in current}) < len(current) / 2:
        return [], len(out)
    return out, 0


def tidy_revisions(cfg, db, lib, app, tick=None, cancelled=None):
    """쓰는 덱이 없는 Rev 를 제외 보관으로 옮긴다. 사용처가 지금 상태여야 한다 (refresh_usages 뒤). 반환: (옮긴 수, 문제 목록)

    [rN 만 제외]와 같은 방식이다: 새 ID 로 떼어 내 그 ID 를 제외한다. 그래서 [제외한 슬라이드…]에서 되살릴 수 있고 보관 기한이 지나면 지워진다.
    직접 뺀 것과 달리 내용을 기억하지 않으므로, 그 내용이 든 덱이 다시 나타나면 새로 등록된다.
    """
    todo, _ = unused_revisions(cfg, db)
    moved, problems = [], []
    for sid, rev in todo:
        if cancelled and cancelled():
            break
        try:
            app = ri.live_app(app)
            moved.append((detach_revision(cfg, db, lib, app, sid, rev), sid, rev))
        except (SystemExit, Exception) as e:
            db.rollback()
            problems.append((f"{sid} r{rev}", tr("정리하지 못했습니다: ") + (str(e) if isinstance(e, SystemExit) else explain(e))))
        if tick:
            tick(tr("Rev 정리: {sid} r{rev}").format(sid=sid, rev=rev))
    if moved:
        sl.remove(cfg, db, lib, [new for new, _, _ in moved], True, reason="unused", action="Rev 정리",
                  notes={new: tr("{sid} r{rev} · 쓰는 덱이 없음").format(sid=sid, rev=rev) for new, sid, rev in moved})
        for new, sid, rev in moved:   # 제외한 슬라이드 목록에서 어디서 뺀 것인지 보이게
            db.execute("UPDATE removed SET title = ? || title WHERE slide_id = ?", (tr("[{sid} r{rev} 자동 정리] ").format(sid=sid, rev=rev), new))
        db.commit()
    left = [new for new, _, _ in moved if db.execute("SELECT 1 FROM slides WHERE slide_id = ?", (new,)).fetchone()]
    if left:   # 파일이 열려 있으면 remove 가 건너뛴다. 떼어 낸 것이 별개 슬라이드로 남는다
        problems.append((", ".join(left), tr("떼어 냈지만 제외하지 못했습니다 (파일이 열려 있음). 목록에서 골라 제외해 주세요")))
    return len(moved) - len(left), problems


# ---------- 그림: 이전 Rev 의 그림, 비교·큰 미리보기용 그림 ----------

def rev_thumb(lib, sid, rev):
    """이전 Rev 의 그림을 넣어 두는 곳 (비교·미리보기용). 현재 Rev 의 그림은 thumbs/ID.png 이다."""
    return lib / "thumbs" / "_history" / f"{sid}_r{rev}.png"


def keep_thumb(db, lib, sid):
    """새 Rev 가 생기기 직전에, 지금의 현재본 그림을 그 Rev 의 그림으로 남겨 둔다. 이미 있으면 그대로 둔다."""
    row = db.execute("SELECT current_rev FROM slides WHERE slide_id = ?", (sid,)).fetchone()
    src = lib / "thumbs" / f"{sid}.png"
    if row and src.exists() and not rev_thumb(lib, sid, row[0]).exists():
        rev_thumb(lib, sid, row[0]).parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, rev_thumb(lib, sid, row[0]))


def preview_file(src, index):
    """큰 그림을 넣어 두는 곳 (이 PC 의 임시 폴더. 라이브러리에는 넣지 않는다). 원본 파일이 바뀌면 다른 이름이 된다."""
    st = Path(src).stat()
    key = hashlib.sha1(f"{src}|{st.st_mtime}|{st.st_size}|{index}".encode("utf-8")).hexdigest()[:16]
    return ri.TMP / "preview" / f"{key}.png"


def render_slides(jobs, width=1600, each=None):
    """슬라이드의 그림을 PowerPoint 로 만든다. jobs: [(파일, 슬라이드 번호, 만들 PNG, 덱인가)]. 하나 만들 때마다 each(PNG) 를 부른다.

    덱은 원본을 열지 않고 임시 복사본을 쓴다. 반환: 만들지 못한 것 [(PNG, 까닭)]
    """
    by_file = collections.defaultdict(list)
    for src, index, out, is_deck in jobs:
        by_file[(str(src), bool(is_deck))].append((index, Path(out)))
    failed = []
    (ri.TMP / "preview").mkdir(parents=True, exist_ok=True)
    app, was_running = ri.start_app()
    try:
        for (src, is_deck), items in by_file.items():
            try:
                path = Path(src)
                if is_deck:
                    path = ri.TMP / ("render_src" + path.suffix)
                    shutil.copy2(src, path)
                app = ri.live_app(app)
                pres = app.Presentations.Open(str(path), -1, 0, 0)
                try:
                    w, h = pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight
                    for index, out in items:
                        pres.Slides(index).Export(str(out), "PNG", width, round(width * h / w))
                        if each:
                            each(out)
                finally:
                    pres.Close()
            except Exception as e:
                failed += [(out, explain(e)) for _, out in items if not out.exists()]
    finally:
        ri.stop_app(app, was_running)
    return failed


def prune_previews(days=30):
    """오래된 큰 그림을 지운다 (다시 만들 수 있는 것이다)."""
    limit = time.time() - days * 86400
    for f in (ri.TMP / "preview").glob("*.png") if (ri.TMP / "preview").exists() else []:
        try:
            if f.stat().st_mtime < limit:
                f.unlink()
        except OSError:
            pass


# ---------- 사용자가 정하는 것: 합치기, 해시가 같은 채로 새 Rev 올리기 ----------


def copy_with_tags(src, dst, tags):
    """1장짜리 라이브러리 파일을 dst 로 복사하면서 슬라이드 태그의 값을 바꾼다. PowerPoint 를 쓰지 않으므로 내용은 한 글자도 달라지지 않는다."""
    with zipfile.ZipFile(src) as z:
        part = scan_deck(src)["slides"][0]["part"]
        rels = _rels(z, part)
        tag_part = None
        for ref in etree.fromstring(z.read(part)).iterfind(".//p:custDataLst/p:tags", NS):   # 도형에 붙은 태그도 있으므로 SLIDE_ID 가 든 것을 찾는다
            p = rels.get(ref.get(R_ID))
            if p in z.namelist() and any(t.get("name") == "SLIDE_ID" for t in etree.fromstring(z.read(p)).iterfind("p:tag", NS)):
                tag_part = p
        if tag_part is None:
            raise RuntimeError(tr("{0}: 슬라이드 태그가 없는 파일입니다").format(Path(src).name))
        doc = etree.fromstring(z.read(tag_part))
        have = {t.get("name"): t for t in doc.iterfind("p:tag", NS)}
        for k, v in tags.items():
            if k in have:
                have[k].set("val", v)
            else:
                etree.SubElement(doc, f"{{{NS['p']}}}tag", name=k, val=v)
        data = etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True)
        with zipfile.ZipFile(dst, "w") as w:
            for item in z.infolist():
                if item.filename == tag_part:
                    w.writestr(item, data)
                else:   # 동영상처럼 큰 것도 있으므로 메모리에 올리지 않고 흘려 보낸다
                    with z.open(item) as a, w.open(item, "w") as b:
                        shutil.copyfileobj(a, b, 1 << 20)


def place(files, moves, mark):
    """파일들의 자리를 한꺼번에 바꾼다 (서로 자리를 맞바꾸는 것도 있다). files: sl.Moves, moves: [(지금 자리, 새 자리, 고쳐 적을 태그 또는 None)]"""
    staged = []
    for k, (src, dst, tags) in enumerate(moves):   # 먼저 모두 임시 이름으로 빼 둔다
        dst.parent.mkdir(parents=True, exist_ok=True)
        tmp = dst.with_name(f"{mark}{k}_{files.token}_{dst.name}")
        if tags:
            files.making(tmp)
            copy_with_tags(src, tmp, tags)
            files.drop(src)
        else:
            files.move(src, tmp)
        staged.append((tmp, dst))
    for tmp, dst in staged:
        files.move(tmp, dst)


def renumber_unread(db, new):
    """ID·Rev 번호가 바뀔 때 '읽지 못한 덱이 쓰던 것'의 기억도 새 번호로 바꾼다. 안 바꾸면 쓰이는 Rev 를 쓰는 덱이 없는 것으로 보고 정리한다.
    new: {(앞 ID, 앞 Rev): (새 ID, 새 Rev)}"""
    rows = [(deck, sid, rev) for deck, sid, rev in db.execute("SELECT deck_path, slide_id, rev FROM unread_usages") if (sid, rev) in new]
    db.executemany("DELETE FROM unread_usages WHERE deck_path = ? AND slide_id = ? AND rev = ?", rows)
    db.executemany("INSERT OR REPLACE INTO unread_usages VALUES (?,?,?)", [(deck, *new[(sid, rev)]) for deck, sid, rev in rows])


def merge_order(db, ids):
    """합칠 슬라이드들의 Rev 를 처음 나온 날짜순으로 늘어놓는다 (한 슬라이드 안의 Rev 순서는 그대로 둔다).

    반환: [{"sid", "rev", "first_seen", "deck", "index", "note", "current": 그 슬라이드의 현재 Rev 인가, "file": 파일이 있는가}]
    """
    current = dict(db.execute(f"SELECT slide_id, current_rev FROM slides WHERE slide_id IN ({','.join('?' * len(ids))})", ids))
    queues = {sid: db.execute("SELECT rev, first_seen, source_deck, source_index, note, file FROM revisions WHERE slide_id = ? ORDER BY rev",
                              (sid,)).fetchall() for sid in ids}
    out = []
    while any(queues.values()):
        sid = min((s for s in ids if queues[s]), key=lambda s: (queues[s][0][1] or "", ids.index(s)))
        rev, first_seen, deck, index, note, file = queues[sid].pop(0)
        out.append({"sid": sid, "rev": rev, "first_seen": first_seen, "deck": deck, "index": index, "note": note,
                    "current": rev == current.get(sid), "file": bool(file) or rev == current.get(sid)})
    return out


def merge_slides(cfg, db, target, order):
    """따로 등록된 슬라이드들을 한 계보로 합친다. order: [(ID, Rev), …] 오래된 것부터, 마지막이 최신. target: 남길 ID.

    합쳐지는 슬라이드의 모든 Rev 가 target 의 Rev 1, 2, … 가 된다. 다른 ID 는 없어지고, 그 번호는 다시 쓰지 않는다.
    PowerPoint 는 쓰지 않는다 (라이브러리 파일의 태그는 파일을 직접 고쳐 적는다). 덱도 건드리지 않는다:
    덱의 태그에 남은 옛 ID·Rev 번호는 스캔이 내용으로 알아보고(classify), 작업 덱의 태그는 다음 스캔 때 고쳐 적는다.
    반환: {"target", "revs": Rev 수, "gone": 없어진 ID 들}
    """
    lib = Path(cfg["library_root"])
    order = [tuple(x) for x in order]
    ids = list(dict.fromkeys(sid for sid, _ in order))
    cols = "slide_id, prefix, seq, title, current_rev, category, text, size, keywords, memo"
    info = {r[0]: dict(zip(cols.split(", "), r)) for r in db.execute(
        f"SELECT {cols} FROM slides WHERE slide_id IN ({','.join('?' * len(ids))})", ids)}
    if len(ids) < 2 or target not in ids or set(ids) != set(info):
        raise SystemExit(tr("합칠 슬라이드를 둘 이상 고르고, 그중 하나를 남길 ID 로 정해 주세요."))
    revs = {(r[0], r[1]): r for r in db.execute(
        f"SELECT slide_id, rev, h_full, h_text, first_seen, source_deck, source_index, file, note FROM revisions "
        f"WHERE slide_id IN ({','.join('?' * len(ids))})", ids)}
    if len(order) != len(revs) or set(order) != set(revs):
        raise SystemExit(tr("그 사이에 대장이 바뀌었습니다. 창을 닫고 다시 해 주세요."))
    edited = sorted({c[0] for c in sl.changed_library(db, lib)} & set(ids))
    if edited:
        raise SystemExit(tr("라이브러리 원본을 고친 뒤 아직 반영하지 않은 슬라이드가 있습니다: {0}\n먼저 [다시 스캔]해 주세요.").format(', '.join(edited)))
    last_sid, last_rev = order[-1]
    if last_rev != info[last_sid]["current_rev"]:   # 제목·본문·그림을 그대로 이어받을 수 있게
        raise SystemExit(tr("맨 아래(최신)에는 합치기 전 어느 한 슬라이드의 최신 Rev 를 두어야 합니다."))

    def old_file(sid, rev):
        return lib / "slides" / f"{sid}.pptx" if rev == info[sid]["current_rev"] else history_file(lib, sid, rev)

    def old_image(sid, rev):
        return lib / "thumbs" / f"{sid}.png" if rev == info[sid]["current_rev"] else rev_thumb(lib, sid, rev)

    total = len(order)
    moves = []   # (지금 자리, 새 자리, 고쳐 적을 태그 또는 None)
    for n, (sid, rev) in enumerate(order, start=1):
        src, dst = old_file(sid, rev), (lib / "slides" / f"{target}.pptx" if n == total else history_file(lib, target, n))
        if src.exists() and sl.is_open(src):
            raise SystemExit(tr("{0} 이 PowerPoint 에서 열려 있습니다. 닫고 다시 해 주세요.").format(src.name))
        if src.exists() and ((sid, rev) != (target, n) or src != dst):   # ID·번호가 그대로여도 현재본 ↔ 이력의 자리는 바뀔 수 있다
            moves.append((src, dst, {"SLIDE_ID": target, "REV": str(n)} if (sid, rev) != (target, n) else None))
        img, img_dst = old_image(sid, rev), (lib / "thumbs" / f"{target}.png" if n == total else rev_thumb(lib, target, n))
        if img.exists() and img != img_dst:
            moves.append((img, img_dst, None))

    db.commit()
    try:
        files = sl.Moves(lib, db)   # 대장을 고치기 전에: 앞서 끊긴 일이 있으면 여기서 마무리하거나 멈춘다
    except RuntimeError as e:
        raise SystemExit(str(e))
    index_dir = lib / "_index"
    shutil.copy2(index_dir / "slidelib.db", index_dir / "slidelib.before_merge.db")   # 합치기 직전의 대장 (가장 최근 1개)

    # 1) 대장을 고친다 (파일을 다 옮긴 뒤에 확정한다)
    gone = [sid for sid in ids if sid != target]
    marks = ",".join("?" * len(ids))
    aliases = db.execute(f"SELECT h_full, h_text, slide_id, rev FROM rev_alias WHERE slide_id IN ({marks})", ids).fetchall()
    new_rev = {key: n for n, key in enumerate(order, start=1)}
    db.execute(f"DELETE FROM revisions WHERE slide_id IN ({marks})", ids)
    db.execute(f"DELETE FROM rev_alias WHERE slide_id IN ({marks})", ids)
    db.execute(f"DELETE FROM lib_cache WHERE slide_id IN ({marks})", ids)
    for (sid, rev), n in new_rev.items():
        _, _, h_full, h_text, first_seen, deck, index, file, note = revs[(sid, rev)]
        kept = f"slides/{target}.pptx" if n == total else (f"slides/_history/{target}_r{n}.pptx" if old_file(sid, rev).exists() else None)
        if (sid, rev) != (target, n):
            note = (f"{note or ''} · " + tr("합치기 전 {sid} r{rev}").format(sid=sid, rev=rev)).strip(" ·")
        db.execute("INSERT INTO revisions VALUES (?,?,?,?,?,?,?,?,?)", (target, n, h_full, h_text, first_seen, deck, index, kept, note))
    for h_full, h_text, sid, rev in aliases:
        db.execute("INSERT OR REPLACE INTO rev_alias VALUES (?,?,?,?)", (h_full, h_text, target, new_rev[(sid, rev)]))
    renumber_unread(db, {key: (target, n) for key, n in new_rev.items()})
    words = list(dict.fromkeys(w.strip() for sid in [target] + gone for w in (info[sid]["keywords"] or "").split(",") if w.strip()))
    memos = list(dict.fromkeys(info[sid]["memo"].strip() for sid in [target] + gone if (info[sid]["memo"] or "").strip()))
    db.execute("UPDATE slides SET current_rev = ?, title = ?, text = ?, size = ?, keywords = ?, memo = ? WHERE slide_id = ?",
               (total, info[last_sid]["title"], info[last_sid]["text"], info[last_sid]["size"],   # 제목·본문·크기는 최신이 되는 쪽의 것
                ", ".join(words) or None, "\n".join(memos) or None, target))                    # 키워드·메모는 모은다
    for sid in gone:
        db.execute("INSERT OR IGNORE INTO collections SELECT name, ?, added_at FROM collections WHERE slide_id = ?", (target, sid))   # 즐겨찾기·모음은 남는 ID 로
        db.execute("DELETE FROM collections WHERE slide_id = ?", (sid,))
        db.execute("DELETE FROM slides WHERE slide_id = ?", (sid,))
        db.execute("DELETE FROM usages WHERE slide_id = ?", (sid,))
        # 번호를 다시 쓰지 않도록 남겨 둔다. 보관 파일이 없으므로 [제외한 슬라이드…] 목록에는 나오지 않는다
        db.execute("INSERT OR REPLACE INTO removed (slide_id, prefix, seq, title, removed_at, reason) VALUES (?,?,?,?,?,?)",
                   (sid, info[sid]["prefix"], info[sid]["seq"], info[sid]["title"], sdb.now(), "merged"))
        sdb.log(db, "합치기", slide_id=target, detail=tr("{sid} (Rev {0}) 를 {target} 에 합침").format(info[sid]['current_rev'], sid=sid, target=target))
    sdb.log(db, "합치기", slide_id=target, detail=tr("Rev 순서: ") + " → ".join(f"{sid} r{rev}" for sid, rev in order))

    # 2) 파일: 먼저 모두 임시 이름으로 빼 두고(태그를 고칠 것은 고친 사본을 만들고), 그다음 제자리에 놓는다.
    #    대장을 확정할 때까지 어디서 실패해도 파일과 대장을 모두 원래대로 돌려놓는다
    try:
        place(files, moves, "~merge")
        for sid in ids:   # 최신이 되지 못한 쪽의 현재본 그림이 남았으면 지운다
            leftover = lib / "thumbs" / f"{sid}.png"
            if sid != target and leftover.exists():
                files.drop(leftover)
        files.confirm(db)
        db.commit()
    except Exception as e:
        db.rollback()
        stuck = files.undo()
        raise SystemExit(tr("합치지 못했습니다 ({0}). {1}").format(sl.why(e), stuck) if stuck else
                         tr("합치지 못했습니다. 라이브러리는 그대로입니다 ({0})").format(sl.why(e)))
    files.finish()
    refresh_usages(cfg, db)
    sdb.export_where_used(db, lib / tr("사용처.xlsx"))
    return {"target": target, "revs": total, "gone": gone}


def reorder_revisions(cfg, db, sid, order):
    """한 슬라이드의 Rev 번호를 order(오래된 것부터, 마지막이 최신) 차례로 1, 2, … 다시 매긴다.

    파일(slides/ · _history/)과 그림, 대장(revisions · rev_alias)을 함께 옮긴다. 합치기와 같은 방식이다.
    덱의 태그에 남은 옛 번호는 스캔이 내용으로 알아보고(classify), 작업 덱의 태그는 다음 스캔 때 고쳐 적는다.
    """
    lib = Path(cfg["library_root"])
    cur = db.execute("SELECT current_rev FROM slides WHERE slide_id = ?", (sid,)).fetchone()
    if not cur:
        raise SystemExit(tr("{sid} 이(가) 라이브러리에 없습니다.").format(sid=sid))
    cur = cur[0]
    revs = {r[0]: r[1:] for r in db.execute(
        "SELECT rev, h_full, h_text, first_seen, source_deck, source_index, file, note FROM revisions WHERE slide_id = ?", (sid,))}
    if sorted(order) != sorted(revs):
        raise SystemExit(tr("그 사이에 대장이 바뀌었습니다. 다시 해 주세요."))
    if sid in {c[0] for c in sl.changed_library(db, lib)}:
        raise SystemExit(tr("라이브러리 원본을 고친 뒤 아직 반영하지 않았습니다. 먼저 [다시 스캔]해 주세요."))

    def old_file(rev):
        return lib / "slides" / f"{sid}.pptx" if rev == cur else history_file(lib, sid, rev)

    def old_image(rev):
        return lib / "thumbs" / f"{sid}.png" if rev == cur else rev_thumb(lib, sid, rev)

    total = len(order)
    moves = []
    for n, rev in enumerate(order, start=1):
        src, dst = old_file(rev), (lib / "slides" / f"{sid}.pptx" if n == total else history_file(lib, sid, n))
        if src.exists() and sl.is_open(src):
            raise SystemExit(tr("{0} 이 PowerPoint 에서 열려 있습니다. 닫고 다시 해 주세요.").format(src.name))
        if src.exists() and (rev != n or src != dst):
            moves.append((src, dst, {"SLIDE_ID": sid, "REV": str(n)} if rev != n else None))
        img, img_dst = old_image(rev), (lib / "thumbs" / f"{sid}.png" if n == total else rev_thumb(lib, sid, n))
        if img.exists() and img != img_dst:
            moves.append((img, img_dst, None))
    if not any(rev != n for n, rev in enumerate(order, start=1)):
        return
    db.commit()
    try:
        files = sl.Moves(lib, db)   # 대장을 확정할 때까지 어디서 실패해도 파일과 대장을 모두 원래대로 돌려놓는다
    except RuntimeError as e:
        raise SystemExit(str(e))
    shutil.copy2(lib / "_index" / "slidelib.db", lib / "_index" / "slidelib.before_reorder.db")   # 직전의 대장 (가장 최근 1개)

    aliases = db.execute("SELECT h_full, h_text, rev FROM rev_alias WHERE slide_id = ?", (sid,)).fetchall()
    new_rev = {rev: n for n, rev in enumerate(order, start=1)}
    db.execute("DELETE FROM revisions WHERE slide_id = ?", (sid,))
    db.execute("DELETE FROM rev_alias WHERE slide_id = ?", (sid,))
    db.execute("DELETE FROM lib_cache WHERE slide_id = ?", (sid,))
    for rev, n in new_rev.items():
        h_full, h_text, first_seen, deck, index, file, note = revs[rev]
        kept = f"slides/{sid}.pptx" if n == total else (f"slides/_history/{sid}_r{n}.pptx" if old_file(rev).exists() else None)
        if rev != n:
            note = (f"{note or ''} · " + tr("r{rev} 에서 번호 조정").format(rev=rev)).strip(" ·")
        db.execute("INSERT INTO revisions VALUES (?,?,?,?,?,?,?,?,?)", (sid, n, h_full, h_text, first_seen, deck, index, kept, note))
    for h_full, h_text, rev in aliases:
        db.execute("INSERT OR REPLACE INTO rev_alias VALUES (?,?,?,?)", (h_full, h_text, sid, new_rev[rev]))
    renumber_unread(db, {(sid, rev): (sid, n) for rev, n in new_rev.items()})
    db.execute("UPDATE slides SET current_rev = ? WHERE slide_id = ?", (total, sid))
    sdb.log(db, "Rev 번호 조정", slide_id=sid, detail=tr("새 순서: ") + " → ".join(f"r{rev}" for rev in order))

    try:
        place(files, moves, "~reorder")
        if order[-1] != cur:   # 최신이 바뀌었으면 제목·본문은 새 최신 파일의 것
            main = lib / "slides" / f"{sid}.pptx"
            if main.exists():
                info = scan_slides(main)[0]
                db.execute("UPDATE slides SET title = ?, text = ?, size = NULL WHERE slide_id = ?", (info["title"], info["text"].lower(), sid))
        files.confirm(db)
        db.commit()
    except Exception as e:
        db.rollback()
        stuck = files.undo()
        raise SystemExit(tr("번호를 바꾸지 못했습니다 ({0}). {1}").format(sl.why(e), stuck) if stuck else
                         tr("번호를 바꾸지 못했습니다. 라이브러리는 그대로입니다 ({0})").format(sl.why(e)))
    files.finish()


def apply_rev_order(cfg, db, sid, order):
    """사용자가 정한 Rev 순서(오래된 것부터, 마지막이 최신)로 번호를 다시 매기고, 작업 덱의 태그를 고쳐 적는다. 반환: 태그 문제 목록

    예: 중간 Rev 로 잘못 끼워 넣은 것을 최신으로 올릴 때 [1, 3, 2]. 지금 최신이 든 덱은 그 뒤 '구버전'으로 보인다.
    """
    before = [r for (r,) in db.execute("SELECT rev FROM revisions WHERE slide_id = ? ORDER BY rev", (sid,))]
    if sorted(order) != before:
        raise SystemExit(tr("Rev 목록이 대장과 다릅니다. 다시 해 주세요."))
    if list(order) == before:
        return []
    reorder_revisions(cfg, db, sid, list(order))
    sdb.log(db, "Rev 순서 바꾸기", slide_id=sid, detail=tr("새 순서: ") + " → ".join(f"r{r}" for r in order) + tr(" (최신 r{0})").format(len(order)))
    db.commit()
    lib = Path(cfg["library_root"])
    app, was_running = ri.start_app()
    try:
        _, problems = retag_decks(cfg, db, lib, app)
    finally:
        ri.stop_app(app, was_running)
    refresh_usages(cfg, db)
    sdb.export_where_used(db, lib / tr("사용처.xlsx"))
    return problems


def insert_revision(cfg, db, deck, index, after, progress=None):
    """덱의 충돌 장(옛 Rev 를 고친 것)을 최신이 아니라 after Rev 바로 다음의 중간 Rev 로 끼워 넣는다.

    예: r1~r4 가 있고 after=2 면 이 장이 새 r3 이 되고 기존 r3→r4, r4→r5. 최신은 그대로(번호만 밀림).
    먼저 최신 위에 새 Rev 로 올린(resolve new_rev: 파일 뽑기·그림·태그) 뒤 번호를 다시 매기고, 덱의 태그를 고쳐 적는다.
    반환: (run 의 보고, 새 Rev 번호)
    """
    rows, _ = load_rows(cfg, db)
    row = next((r for r in rows if r["deck"] == deck and r["index"] == index), None)
    K = Known(db)
    K.mark_copies(rows)
    u = classify(row, K) if row else None
    if not u or u["state"] not in ("충돌", "로컬수정"):
        raise SystemExit(tr("이 슬라이드는 지금 충돌 상태가 아닙니다. 다시 스캔해 주세요."))
    sid, cur = u["sid"], K.current[u["sid"]]
    if not 0 <= after < cur:
        raise SystemExit(tr("끼워 넣을 자리가 맞지 않습니다 (r0~r{0} 다음).").format(cur - 1))
    report = resolve(cfg, db, deck, index, "new_rev", progress)
    top = db.execute("SELECT current_rev FROM slides WHERE slide_id = ?", (sid,)).fetchone()[0]
    if top != cur + 1:
        raise SystemExit(tr("새 Rev 로 올리지 못해 끼워 넣지 않았습니다:\n") + summarize(report))
    order = list(range(1, after + 1)) + [top] + list(range(after + 1, cur + 1))
    reorder_revisions(cfg, db, sid, order)
    new = after + 1
    db.execute("UPDATE revisions SET first_seen = ?, note = ? WHERE slide_id = ? AND rev = ?",
               (row["date"].isoformat() if hasattr(row["date"], "isoformat") else str(row["date"]),
                tr("덱에서 수정 · r{after} 다음에 끼워 넣음 (뒤 Rev 는 번호가 밀림)").format(after=after), sid, new))
    sdb.log(db, "Rev 끼워 넣기", slide_id=sid, deck_path=deck, detail=tr("#{index} → r{new} (r{after} 다음). 최신은 r{top}").format(index=index, new=new, after=after, top=top))
    db.commit()
    # 방금 적은 덱의 태그는 r{top} 이므로 바로 고쳐 적는다 (안 해도 다음 스캔 때 내용으로 알아보고 고친다)
    lib = Path(cfg["library_root"])
    app, was_running = ri.start_app()
    try:
        _, problems = retag_decks(cfg, db, lib, app)
    finally:
        ri.stop_app(app, was_running)
    report["problems"] += problems
    refresh_usages(cfg, db)
    sdb.export_where_used(db, lib / tr("사용처.xlsx"))
    return report, new


def promote_same(cfg, db, deck, index, progress=None):
    """덱의 슬라이드를 내용 해시가 같더라도 새 Rev 로 올린다 (글꼴·색처럼 해시에 잡히지 않는 서식만 고친 경우).

    그 덱의 슬라이드에는 새 Rev 번호를 태그로 적는다. 태그가 있는 다른 덱은 구버전이 된다.
    태그가 없는 덱은 내용으로만 알아보므로 새 Rev 와 구별하지 못하고 최신으로 보인다.
    """
    lib = Path(cfg["library_root"])
    rows, _ = load_rows(cfg, db)
    row = next((r for r in rows if r["deck"] == deck and r["index"] == index), None)
    K = Known(db)
    K.mark_copies(rows)
    u = classify(row, K) if row else None
    if not u or u["state"] != "최신":
        raise SystemExit(tr("최신 Rev 가 그대로 들어 있는 슬라이드만 이렇게 올릴 수 있습니다.\n"
                         "내용을 고친 슬라이드는 [다시 스캔]이 알아서 올리고, 충돌은 현황 탭에서 처리합니다."))
    if not row.get("live") and sl.is_open(Path(deck)):   # 이 PC 의 PowerPoint 에 열린 덱은 열린 문서에서 뽑고 적으므로 닫지 않아도 된다
        raise SystemExit(tr("덱이 다른 곳에서 열려 있거나 PowerPoint 가 응답하지 않습니다. 잠시 뒤 다시 해 주세요."))
    sid = u["sid"]
    if sid in {c[0] for c in sl.changed_library(db, lib)}:
        raise SystemExit(tr("라이브러리 원본도 고쳐져 있습니다. 먼저 [다시 스캔]해 주세요."))
    spec = {"sid": sid, "rev": K.current[sid] + 1, "collapse": False, "note": tr("수동 개정 (서식만 고침)"),
            "h_full": row["h_full"], "h_text": row["h_text"], "title": row["title"], "text": row["text"], "deck": deck, "index": index,
            "src_deck": deck, "src_index": index, "src_uid": row.get("uid"), "first_seen": datetime.date.today().isoformat()}
    tags = sl.tags_for(cfg, sid, spec["rev"], row["h_full"], row["h_text"])
    plan = {"promote": [spec], "conflicts": [], "new_slides": [], "new_revs": [], "retag": {deck: 1}, "files": 1,
            "force_tags": {deck: {index: (tags, row["h_text"])}}}
    return run(cfg, db, plan, progress)


def find_returning(cfg, db, folders):
    """새로 넣은 스캔 폴더 안에, 예전에 제외했거나 완전히 삭제한 슬라이드의 내용이 있는지 찾는다.

    반환: [{"sid", "title", "reason": manual/folder, "archived": 보관 파일이 남아 있는가}]
    """
    rows, _ = load_rows(cfg, db)
    backfill_ignored(cfg, db)
    K = Known(db)
    seen = {r["h_text"] for r in rows if not r["skip"] and any(Path(r["deck"]).is_relative_to(f) for f in folders)}
    hit = {sid for h, sid in db.execute("SELECT h_text, slide_id FROM ignored") if h in seen and h not in K.by_text}
    return [{"sid": sid, "title": title, "reason": reason, "archived": folder is not None}
            for sid, title, _, folder, reason in sl.removed_list(db, Path(cfg["library_root"])) if sid in hit]


def apply_returning(cfg, db, items, restore):
    """find_returning 이 찾은 슬라이드에 대한 사용자의 답을 반영한다.

    restore=True : 보관 중인 것은 원래 ID 로 되살리고, 완전히 삭제한 것은 내용 기억을 지워 다음 등록 때 새 슬라이드로 들어가게 한다.
    restore=False: 모두 '직접 제외'로 바꿔, 스캔해도 등록되지 않게 한다.
    """
    lib = Path(cfg["library_root"])
    if restore:
        kept = [i["sid"] for i in items if i["archived"]]
        if kept:
            sl.restore(cfg, db, lib, kept, True)
        for i in items:
            if not i["archived"]:
                db.execute("DELETE FROM ignored WHERE slide_id = ?", (i["sid"],))
                sdb.log(db, "다시 등록 허용", slide_id=i["sid"], detail=tr("완전히 삭제했던 슬라이드. 스캔 때 새 슬라이드로 등록"))
    else:
        for i in items:
            db.execute("UPDATE removed SET reason = 'manual' WHERE slide_id = ?", (i["sid"],))
    db.commit()
