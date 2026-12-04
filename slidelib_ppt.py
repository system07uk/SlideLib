"""열려 있는 PowerPoint 와 주고받기.

    insert(cfg, ids)   지금 PowerPoint 에서 보고 있는 덱의, 보고 있는 슬라이드 바로 뒤에 라이브러리 슬라이드를 넣는다
    selection()        PowerPoint 에서 고른 슬라이드의 태그를 읽어 온다 (라이브러리의 무엇인지 찾는 데 쓴다)
    where()            지금 넣으면 어디에 들어가는지 (화면 안내용)

스캔·교체와 달리 사용자가 작업 중인 PowerPoint 를 그대로 쓴다. PowerPoint 를 새로 띄우거나 끄지 않고, 덱을 저장하지도 않는다.
넣은 것은 PowerPoint 에서 Ctrl+Z 로 되돌릴 수 있다.
"""
import hashlib
import tempfile
import zipfile
from pathlib import Path

import pythoncom
import win32com.client.dynamic
import win32gui
from lxml import etree

import slidelib as sl
import slidelib_db as sdb
from slidelib_scan import NS
from slidelib_i18n import tr

PP_SELECTION_SLIDES = 1
EMU_PER_POINT = 12700


def attach():
    """실행 중인 PowerPoint 에 붙는다. 꺼져 있으면 새로 띄우지 않고 알려 준다."""
    pythoncom.CoInitialize()
    try:
        unknown = pythoncom.GetActiveObject("PowerPoint.Application")
        return win32com.client.dynamic.Dispatch(unknown.QueryInterface(pythoncom.IID_IDispatch))
    except pythoncom.com_error:
        # PowerPoint 는 한 번 다른 창으로 넘어간 뒤에야 찾을 수 있게 등록된다. 창이 화면에 떠 있으면 실행 중인 것이므로 그대로 붙는다
        if not has_window():
            raise RuntimeError(tr("PowerPoint 가 실행 중이 아닙니다. 덱을 PowerPoint 에서 먼저 열어 주세요."))
        return win32com.client.dynamic.Dispatch("PowerPoint.Application")


def open_files():
    """실행 중인 PowerPoint 에 열려 있는 파일들의 FullName (로컬 경로, OneDrive 는 웹 주소).

    PowerPoint 가 꺼져 있으면 빈 목록이다 (새로 띄우지 않는다). 응답하지 않을 때도 빈 목록이다 (잠금 파일 확인만 남는다).
    """
    try:
        app = attach()
        return [app.Presentations(i).FullName for i in range(1, app.Presentations.Count + 1)]
    except (RuntimeError, pythoncom.com_error, AttributeError):
        return []


# ---------- 열려 있는 덱을 그대로 다루기 (스캔이 쓴다) ----------
# 열린 덱의 파일은 직접 열 수 없고(자동 저장), 파일에 태그를 적어도 PowerPoint 가 자기 내용으로 다시 덮어쓴다.
# 그래서 읽을 때는 열린 문서의 지금 상태를 떠내고(SaveCopyAs), 태그는 열린 문서에 직접 적는다 (저장은 PowerPoint 가 한다).

def live_decks(app=None):
    """실행 중인 PowerPoint 에 열려 있는 덱: [(FullName, 열린 문서)]. 꺼져 있거나 응답하지 않으면 빈 목록 (새로 띄우지 않는다).
    열린 문서는 이 함수를 부른 스레드에서만 써야 한다."""
    try:
        app = app or attach()
        return [(app.Presentations(i).FullName, app.Presentations(i)) for i in range(1, app.Presentations.Count + 1)]
    except (RuntimeError, pythoncom.com_error, AttributeError):
        return []


def find_live(path, decks):
    """덱 파일이 PowerPoint 에 열려 있으면 그 열린 문서, 아니면 None. decks: live_decks() 의 결과."""
    return next((pres for name, pres in decks if sl.same_file(path, name)), None)


def unsaved(pres):
    """열린 문서에 저장 안 한 편집이 있는가. 물을 수 없으면(PowerPoint 가 바쁨) None."""
    try:
        return not pres.Saved
    except (pythoncom.com_error, AttributeError):
        return None


def snapshot(pres, out):
    """열린 문서의 지금 상태(저장 안 한 편집 포함)를 out 에 떠낸다. 원본 파일과 열린 문서는 그대로다."""
    Path(out).parent.mkdir(parents=True, exist_ok=True)
    pres.SaveCopyAs(str(out))


def write_live_tags(app, pres, tags, uids):
    """열린 문서의 슬라이드에 태그를 적는다. tags: {번호: {태그: 값}}, uids: {번호: 슬라이드 고유 번호}. 반환: 적은 장 수

    장은 번호가 아니라 고유 번호(SlideID)로 찾는다 — 스캔한 뒤 사용자가 장을 옮겼어도 엉뚱한 장에 적지 않는다. 그 사이 지워진 장은 건너뛴다.
    앞뒤로 실행 취소 묶음을 끊어, 사용자가 Ctrl+Z 를 누를 때 태그 기록이 편집과 한 덩어리로 되돌아가지 않게 한다.
    """
    if pres.ReadOnly:
        raise RuntimeError(tr("읽기 전용으로 열려 있습니다"))
    app.StartNewUndoEntry()
    count, n = pres.Slides.Count, 0
    try:
        for index, t in sorted(tags.items()):
            uid = uids.get(index)
            if uid:
                try:
                    slide = pres.Slides.FindBySlideID(uid)
                except pythoncom.com_error:
                    continue   # 그 사이 지워진 장
            elif index <= count:
                slide = pres.Slides(index)
            else:
                continue
            for k, v in t.items():
                slide.Tags.Add(k, v)
            n += 1
    finally:
        app.StartNewUndoEntry()
    return n


def delete_live(pres, uids):
    """열린 문서에서 장을 지운다. uids: 지울 장의 고유 번호. 하나라도 찾을 수 없으면(그 사이 덱이 바뀜) 아무것도 지우지 않고 오류.
    앞뒤로 실행 취소 묶음을 끊어, Ctrl+Z 한 번에 지운 장이 모두 돌아오게 한다."""
    if pres.ReadOnly:
        raise RuntimeError(tr("읽기 전용으로 열려 있습니다"))
    try:
        targets = [pres.Slides.FindBySlideID(u) for u in uids]
    except pythoncom.com_error:
        raise RuntimeError(tr("그 사이에 덱이 바뀌었습니다. [다시 스캔] 후 다시 해 주세요"))
    app = pres.Application
    app.StartNewUndoEntry()
    try:
        for slide in targets:
            slide.Delete()
    finally:
        app.StartNewUndoEntry()


def has_window():
    """PowerPoint 의 창이 화면에 있는가. 스캔 등이 뒤에서 띄운 보이지 않는 PowerPoint 는 치지 않는다."""
    found = []

    def each(hwnd, _):
        if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "PPTFrameClass":
            found.append(hwnd)
        return True

    win32gui.EnumWindows(each, None)
    return bool(found)


def busy(e):
    return tr("PowerPoint 가 지금 응답하지 않습니다. 대화 상자가 떠 있으면 닫은 뒤 다시 해 주세요.\n({0})").format(sl.why(e))


def in_protected_view(app):
    """지금 앞에 있는 창이 제한된 보기인가 (인터넷·메일에서 받은 파일). 그때는 PowerPoint 가 덱의 창을 알려 주지 않는다."""
    try:
        return app.ActiveProtectedViewWindow is not None
    except pythoncom.com_error:
        return False


def picked_slides(win):
    """창에서 고른 슬라이드들. 고른 것이 없으면 지금 보고 있는 슬라이드 1장. 마스터 보기처럼 슬라이드가 없는 화면이면 빈 목록."""
    try:
        sel = win.Selection
        if sel.Type == PP_SELECTION_SLIDES:
            rng = sel.SlideRange
            return sorted((rng.Item(i) for i in range(1, rng.Count + 1)), key=lambda s: s.SlideIndex)
    except pythoncom.com_error:
        pass
    try:
        slide = win.View.Slide
        slide.SlideIndex
        return [slide]
    except (pythoncom.com_error, AttributeError):
        return []


def is_library_original(pres):
    """라이브러리의 1장짜리 원본 파일을 [원본 열기]로 열어 둔 것인가. 여기에 다른 슬라이드를 넣으면 안 된다."""
    if pres.Slides.Count != 1:
        return False
    sid = pres.Slides(1).Tags.Item("SLIDE_ID")
    return bool(sid) and pres.Name.startswith(sid)


def target(app, insert=False):
    """지금 보고 있는 덱, 그 창, 고른 슬라이드들. insert 면 넣을 수 없는 상황을 걸러 낸다."""
    try:
        win = app.ActiveWindow
        pres = win.Presentation
    except pythoncom.com_error:
        if in_protected_view(app):
            raise RuntimeError(tr("PowerPoint 의 맨 앞 창이 제한된 보기입니다. 그 창에서 [편집 사용]을 누르거나 창을 닫은 뒤 다시 해 주세요."))
        if app.Presentations.Count == 0:
            raise RuntimeError(tr("PowerPoint 에 열려 있는 덱이 없습니다. 덱을 먼저 열어 주세요."))
        raise RuntimeError(tr("PowerPoint 에서 덱의 창을 찾지 못했습니다. 덱의 창을 한 번 클릭한 뒤 다시 해 주세요."))
    if insert:
        if app.SlideShowWindows.Count:
            raise RuntimeError(tr("슬라이드 쇼가 진행 중입니다. 쇼를 끝낸 뒤 다시 해 주세요."))
        if is_library_original(pres):
            raise RuntimeError(tr("지금 보고 있는 것은 라이브러리 원본({0})입니다. 넣을 덱의 창을 한 번 클릭한 뒤 다시 해 주세요.").format(pres.Name))
    return pres, win, picked_slides(win)


def slide_size(path):
    """파일의 슬라이드 크기 (가로, 세로), pt."""
    with zipfile.ZipFile(path) as z:
        sz = etree.fromstring(z.read("ppt/presentation.xml")).find("p:sldSz", NS)
    return int(sz.get("cx")) / EMU_PER_POINT, int(sz.get("cy")) / EMU_PER_POINT


def resized(path, size):
    """이 파일의 슬라이드를 크기가 size(pt) 인 덱에 넣으면 배치가 다시 계산되는가 (= 슬라이드 크기가 다른가).

    그런 슬라이드는 덱에 들어간 뒤의 해시가 라이브러리의 것과 달라서, 그대로 두면 다음 스캔이 "덱에서 고친 것"으로 본다.
    """
    try:
        w, h = slide_size(path)
    except Exception:
        return True
    return abs(w - size[0]) > 0.5 or abs(h - size[1]) > 0.5


def where():
    """지금 넣으면 들어갈 자리: {"deck", "path", "after", "count"}. 넣을 수 없으면 {"problem": 이유}
    path 는 덱의 경로(OneDrive 의 파일은 웹 주소). 화면이 대장의 어느 덱인지 찾아 '태그 없는 덱'인지 알리는 데 쓴다."""
    try:
        pres, win, picked = target(attach(), insert=True)
        return {"deck": pres.Name, "path": pres.FullName, "after": picked[-1].SlideIndex if picked else pres.Slides.Count,
                "count": pres.Slides.Count}
    except RuntimeError as e:
        return {"problem": str(e)}
    except pythoncom.com_error:
        return {"problem": tr("PowerPoint 가 지금 응답하지 않습니다.")}


def insert(cfg, ids):
    """라이브러리 슬라이드를 지금 보고 있는 슬라이드(여러 장을 골랐으면 마지막 것) 뒤에 차례로 넣는다. 덱의 서식(마스터)을 따른다.

    반환: {"deck": 덱 이름, "after": 이 번호 뒤에 넣었다, "count": 넣은 장 수, "total": 넣은 뒤의 전체 장 수, "fitted": 크기를 맞춘 슬라이드}
    """
    lib = Path(cfg["library_root"])
    files = {sid: lib / "slides" / f"{sid}.pptx" for sid in ids}
    missing = [sid for sid, f in files.items() if not f.exists()]
    if missing:
        raise RuntimeError(tr("라이브러리 파일이 없습니다: ") + ", ".join(missing))
    app = attach()
    done = 0
    try:
        pres, win, picked = target(app, insert=True)
        name = pres.Name
        after = picked[-1].SlideIndex if picked else pres.Slides.Count
        size = (pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight)
        db = sdb.connect(cfg)
        cur = sl.current_hashes(db)
        fitted = []
        app.StartNewUndoEntry()   # Ctrl+Z 한 번에 이번에 넣은 것만 되돌아가게 끊는다
        for sid in ids:
            if pres.Slides.InsertFromFile(str(files[sid]), after + done, 1, 1) != 1:
                raise RuntimeError(tr("{sid} 를 넣지 못했습니다.").format(sid=sid))
            done += 1
            new = pres.Slides(after + done)
            if new.Tags.Item("SLIDE_ID") != sid and sid in cur:   # 라이브러리 파일에 태그가 없던 경우
                for k, v in sl.tags_for(cfg, sid, *cur[sid]).items():
                    new.Tags.Add(k, v)
            if resized(files[sid], size):   # 이 덱에서의 해시는 저장된 뒤에야 알 수 있다. 다음 스캔 때 적는다
                new.Tags.Add("CONTENT_HASH", sl.HASH_PENDING)
                fitted.append(sid)
            sdb.log(db, "열린 덱에 넣기", slide_id=sid, deck_path=name, detail=f"#{after + done}")
        db.commit()
        try:
            win.View.GotoSlide(after + done)   # 방금 넣은 마지막 슬라이드를 보여 준다. 이어서 넣으면 그 뒤에 들어간다
        except pythoncom.com_error:
            pass
        return {"deck": name, "after": after, "count": done, "total": pres.Slides.Count, "fitted": fitted}
    except (pythoncom.com_error, RuntimeError) as e:
        note = tr("\n{done}장은 이미 들어갔습니다. PowerPoint 에서 확인해 주세요.").format(done=done) if done else ""
        raise RuntimeError((str(e) if isinstance(e, RuntimeError) else busy(e)) + note)


def insert_from_deck(cfg, deck, indexes):
    """덱 파일의 장 몇 개를 그 모습 그대로 지금 보고 있는 슬라이드 뒤에 차례로 넣는다 (라이브러리에 없는 장도, 숨김·노트·태그 포함).

    원본 덱은 열지 않고 임시 복사본에서 넣는다 (PowerPoint 에 열려 있어도 저장된 파일 기준). 받는 덱은 저장하지 않는다.
    반환: insert 와 같은 모양 {"deck", "after", "count", "total", "fitted"}
    """
    src = Path(deck)
    if not src.exists():
        raise RuntimeError(tr("덱 파일이 없습니다: {deck}").format(deck=deck))
    tmp_dir = Path(tempfile.gettempdir()) / "slidelib_register" / "copy_src"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    tmp = tmp_dir / ("src_" + hashlib.sha1(str(src).lower().encode("utf-8")).hexdigest()[:10] + src.suffix)
    sl.copy_wait(src, tmp)
    total_src = len(sl.scan_deck(tmp)["slides"])
    bad = [i for i in indexes if not 1 <= i <= total_src]
    if bad:
        raise RuntimeError(tr("덱에 없는 번호입니다: {bad} (덱은 {total_src}장). [다시 스캔] 뒤에 다시 해 주세요.").format(bad=bad, total_src=total_src))
    app = attach()
    done = 0
    try:
        pres, win, picked = target(app, insert=True)
        name = pres.Name
        after = picked[-1].SlideIndex if picked else pres.Slides.Count
        fit = resized(tmp, (pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight))
        db = sdb.connect(cfg)
        app.StartNewUndoEntry()   # Ctrl+Z 한 번에 이번에 넣은 것만 되돌아가게 끊는다
        for i in indexes:
            if pres.Slides.InsertFromFile(str(tmp), after + done, i, i) != 1:
                raise RuntimeError(tr("#{i} 를 넣지 못했습니다.").format(i=i))
            done += 1
            new = pres.Slides(after + done)
            sid = new.Tags.Item("SLIDE_ID")
            if fit and sid:   # 크기가 다른 덱: 이 덱에서의 해시는 저장된 뒤에야 알 수 있다. 다음 스캔 때 적는다
                new.Tags.Add("CONTENT_HASH", sl.HASH_PENDING)
            sdb.log(db, "열린 덱에 넣기", slide_id=sid or "", deck_path=name, detail=tr("#{0} ← {1} #{i} (덱에 든 모습 그대로)").format(after + done, src.name, i=i))
        db.commit()
        try:
            win.View.GotoSlide(after + done)
        except pythoncom.com_error:
            pass
        return {"deck": name, "after": after, "count": done, "total": pres.Slides.Count, "fitted": [f"#{i}" for i in indexes] if fit else []}
    except (pythoncom.com_error, RuntimeError) as e:
        note = tr("\n{done}장은 이미 들어갔습니다. PowerPoint 에서 확인해 주세요.").format(done=done) if done else ""
        raise RuntimeError((str(e) if isinstance(e, RuntimeError) else busy(e)) + note)
    finally:
        tmp.unlink(missing_ok=True)


def slide_title(slide):
    try:
        if slide.Shapes.HasTitle:
            return " ".join(slide.Shapes.Title.TextFrame.TextRange.Text.split())
    except pythoncom.com_error:
        pass
    return ""


def selection():
    """PowerPoint 에서 고른 슬라이드들.

    반환: {"deck": 덱 이름, "path": 경로(OneDrive 의 파일은 웹 주소), "count": 전체 장 수,
           "slides": [{"index", "sid", "rev", "title"}]}   태그가 없는 슬라이드는 sid 가 빈 문자열이다
    """
    app = attach()
    try:
        pres, win, picked = target(app)
        if not picked:
            raise RuntimeError(tr("PowerPoint 에서 슬라이드를 먼저 골라 주세요."))
        return {"deck": pres.Name, "path": pres.FullName, "count": pres.Slides.Count,
                "slides": [{"index": s.SlideIndex, "sid": s.Tags.Item("SLIDE_ID"), "rev": s.Tags.Item("REV"), "title": slide_title(s)}
                           for s in picked]}
    except pythoncom.com_error as e:
        raise RuntimeError(busy(e))
