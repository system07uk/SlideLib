"""초기 등록: 등록 후보 엑셀에서 Y 로 표시한 장표를 라이브러리에 등록한다.

실행:
    python register_initial.py plan    <등록후보.xlsx>   채번 계획만 만들어 보여준다 (아무것도 수정하지 않음)
    python register_initial.py apply                     백업 → 임시 복사본 시험 → 대상 덱 태그 기록 → 라이브러리 저장 → 대장 기록
    python register_initial.py history                   이전 Rev 를 옛 덱의 복사본에서 뽑아 _history 에 보관

수정하는 덱은 최신화 대상 폴더(update_folders)의 덱뿐이다. 그 밖의 덱은 읽기만 하고,
이전 Rev 추출도 임시 복사본에서 한다.
"""
import collections
import json
import shutil
import sys
import tempfile
import time
from pathlib import Path

import pythoncom
import win32com.client
import win32com.client.dynamic
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
import make_candidates as mc  # noqa: E402
import slidelib_db as sdb  # noqa: E402
from slidelib_scan import scan_deck  # noqa: E402
from slidelib_i18n import tr  # noqa: E402

TMP = Path(tempfile.gettempdir()) / "slidelib_register"


def plan_path(cfg):
    return Path(cfg["library_root"]) / "_index" / "initial_plan.json"


# ---------- 계획 ----------

def make_plan(cfg, xlsx):
    folder = Path(cfg["scan_folders"][0])
    target = mc.sdb_target(cfg, folder)
    choice = {}
    for r in load_workbook(xlsx)["등록 후보"].iter_rows(min_row=2, values_only=True):
        choice[(r[3] or "", r[4], r[5])] = (r[1], r[2])

    picked = []
    for cl in mc.build_lineages(mc.load(folder)):
        rep = cl[-1]["rep"]
        if not rep["deck"].startswith(target):
            continue   # 최신본이 대상 덱에 없는 계보는 이번 등록 범위가 아니다
        key = (rep["title"], rep["deck"], rep["index"])
        if key not in choice:
            raise SystemExit(tr("엑셀과 현재 덱 상태가 다릅니다 (엑셀에 없는 장표: {key}). 후보 엑셀을 다시 만들어 주세요.").format(key=key))
        if choice[key][0] == "Y":
            picked.append((cl, choice[key][1]))
    decks = {cl[-1]["rep"]["deck"] for cl, _ in picked}
    if len(decks) != 1:
        raise SystemExit(tr("대상 덱이 1개가 아닙니다: {decks}").format(decks=decks))
    deck = decks.pop()
    deck_file = folder / deck

    seq = collections.Counter()
    items = []
    for cl, prefix in sorted(picked, key=lambda x: x[0][-1]["rep"]["index"]):
        seq[prefix] += 1
        sid = cfg["id_format"].format(prefix=prefix, seq=seq[prefix])
        revs = [{"rev": i, "h_text": m["rep"]["h_text"], "h_full": m["rep"]["h_full"], "first_seen": m["first"].isoformat(),
                 "deck": m["rep"]["deck"], "index": m["rep"]["index"]} for i, m in enumerate(cl, start=1)]
        items.append({"slide_id": sid, "prefix": prefix, "seq": seq[prefix], "title": cl[-1]["rep"]["title"], "revs": revs,
                      "target": [{"index": r["index"], "h_full": r["h_full"], "h_text": r["h_text"]}
                                 for r in cl[-1]["inst"] if r["deck"] == deck]})
    st = deck_file.stat()
    plan = {"deck": deck, "deck_file": str(deck_file), "deck_mtime": st.st_mtime, "deck_size": st.st_size,
            "lib_id": cfg["lib_id"], "items": items}
    plan_path(cfg).write_text(json.dumps(plan, ensure_ascii=False, indent=1), encoding="utf-8")
    return plan


# ---------- PowerPoint ----------

def sl_put(src, dst):
    import slidelib   # slidelib 이 이 모듈을 쓰므로 여기서 부른다
    slidelib.put_file(src, dst)


def start_app():
    pythoncom.CoInitialize()
    try:
        win32com.client.GetActiveObject("PowerPoint.Application")
        was_running = True
    except pythoncom.com_error:
        was_running = False
    return win32com.client.dynamic.Dispatch("PowerPoint.Application"), was_running


def stop_app(app, was_running):
    try:
        app = live_app(app)
        if not was_running and app.Presentations.Count == 0:
            app.Quit()
    except pythoncom.com_error:
        pass   # 이미 종료됨


def live_app(app):
    """PowerPoint 가 도중에 종료됐으면(사용자가 창을 닫는 등) 다시 띄워서 돌려준다."""
    try:
        app.Presentations.Count
        return app
    except Exception:
        time.sleep(2)
        return win32com.client.dynamic.Dispatch("PowerPoint.Application")


def write_tags(app, path, tag_plan):
    """tag_plan: {슬라이드 번호: {태그: 값}}"""
    pres = app.Presentations.Open(str(path), 0, 0, 0)
    try:
        for index, tags in tag_plan.items():
            for k, v in tags.items():
                pres.Slides(index).Tags.Add(k, v)
        pres.Save()
    finally:
        pres.Close()


def close_strays(app, name):
    """앞선 실패로 열린 채 남은 작업용 복사본을 닫는다 (읽기 전용으로 연 임시 파일뿐이다)."""
    for i in range(app.Presentations.Count, 0, -1):
        if app.Presentations(i).Name == name:
            app.Presentations(i).Close()


def extract_slide(app, src, index, out, tags=None, thumb=None):
    """_extract_slide 를 최대 3번 시도한다. 사용자가 PowerPoint 를 만지는 순간에는 COM 호출이 거부될 수 있다."""
    for attempt in range(3):
        try:
            return _extract_slide(app, src, index, out, tags, thumb)
        except Exception:
            if attempt == 2:
                raise
            time.sleep(5)
            app = live_app(app)
            close_strays(app, Path(src).name)


def prune_unused(pres):
    """슬라이드가 쓰지 않는 마스터와 레이아웃을 지운다. 1장짜리 파일이 덱 전체의 서식 자원을 끌고 다니지 않게 한다."""
    used_designs = {pres.Slides(i).Design.Name for i in range(1, pres.Slides.Count + 1)}
    used_layouts = {pres.Slides(i).CustomLayout.Name for i in range(1, pres.Slides.Count + 1)}
    for d in range(pres.Designs.Count, 0, -1):
        design = pres.Designs(d)
        if design.Name not in used_designs:
            design.Delete()
            continue
        layouts = design.SlideMaster.CustomLayouts
        for i in range(layouts.Count, 0, -1):
            if layouts(i).Name not in used_layouts:
                try:
                    layouts(i).Delete()
                except pythoncom.com_error:
                    pass   # 사용 중이라 지울 수 없는 레이아웃은 둔다


def compact_library(cfg):
    """이미 저장된 라이브러리 파일에서 안 쓰는 마스터·레이아웃을 지운다. 내용과 태그가 그대로인지 확인한다."""
    lib = Path(cfg["library_root"])
    files = sorted((lib / "slides").glob("*.pptx")) + sorted((lib / "slides" / "_history").glob("*.pptx"))
    app, was_running = start_app()
    before_total = after_total = 0
    problems = []
    try:
        for f in files:
            ref = scan_deck(f)["slides"][0]
            size = f.stat().st_size
            tmp = TMP / "compact.pptx"
            TMP.mkdir(parents=True, exist_ok=True)
            shutil.copy2(f, tmp)
            app = live_app(app)
            pres = app.Presentations.Open(str(tmp), 0, 0, 0)
            try:
                prune_unused(pres)
                pres.Save()
            finally:
                pres.Close()
            got = scan_retry(tmp)["slides"]
            if len(got) != 1 or (got[0]["h_full"], got[0]["h_text"], got[0]["tags"]) != (ref["h_full"], ref["h_text"], ref["tags"]):
                problems.append(f.name)   # 원래 파일을 그대로 둔다
                continue
            sl_put(tmp, f)
            before_total += size
            after_total += f.stat().st_size
    finally:
        stop_app(app, was_running)
    print(tr("{0}개 정리: {1:.1f}MB → {2:.1f}MB, 그대로 둔 파일 {3}").format(len(files), before_total / 1e6, after_total / 1e6, problems or tr('없음')))


def _extract_slide(app, src, index, out, tags=None, thumb=None):
    """src 의 index 번 슬라이드만 남긴 1장짜리 파일을 out 에 저장한다. src 는 읽기 전용으로 연다."""
    pres = app.Presentations.Open(str(src), -1, 0, 0)
    try:
        slide = pres.Slides(index)
        if thumb:
            slide.Export(str(thumb), "PNG", 640, 360)
        for i in range(pres.Slides.Count, 0, -1):
            if i != index:
                pres.Slides(i).Delete()
        slide = pres.Slides(1)
        prune_unused(pres)
        slide.SlideShowTransition.Hidden = 0   # 숨김은 덱마다의 상태이므로 원본에는 남기지 않는다
        for k, v in (tags or {}).items():
            slide.Tags.Add(k, v)
        pres.SaveAs(str(out))
    finally:
        pres.Close()


def scan_retry(path):
    for attempt in range(6):   # OneDrive 가 저장 직후 파일을 잠깐 잡고 있을 수 있다
        try:
            return scan_deck(path)
        except Exception:
            if attempt == 5:
                raise
            time.sleep(2)


def verify_tagged(path, before, tag_plan):
    """태그가 계획대로 들어갔고, 슬라이드 수·순서·내용이 태그 기록 전과 같은지 확인한다."""
    after = scan_retry(path)["slides"]
    if len(after) != len(before):
        return tr("슬라이드 수가 달라짐: {0} → {1}").format(len(before), len(after))
    for b, a in zip(before, after):
        if (b["h_full"], b["h_text"]) != (a["h_full"], a["h_text"]):
            return tr("{0}번 슬라이드 내용이 달라짐").format(a['index'])
        want = tag_plan.get(a["index"])
        if want is None and a["tags"] != b["tags"]:
            return tr("{0}번: 대상이 아닌 슬라이드의 태그가 바뀜").format(a['index'])
        if want is not None and any(a["tags"].get(k) != v for k, v in want.items()):
            return tr("{0}번: 태그가 계획과 다름 {1}").format(a['index'], a['tags'])
    return None


# ---------- 적용 ----------

def apply(cfg):
    plan = json.loads(plan_path(cfg).read_text(encoding="utf-8"))
    lib = Path(cfg["library_root"])
    deck_file = Path(plan["deck_file"])
    db = sdb.connect(cfg)
    registered = {r[0] for r in db.execute("SELECT slide_id FROM slides")}
    if not registered <= {it["slide_id"] for it in plan["items"]}:
        raise SystemExit(tr("대장에 이 계획에 없는 슬라이드가 있습니다. 초기 등록은 빈 라이브러리에서만 실행합니다."))
    resume = bool(registered)   # 태그 기록까지 끝난 뒤 중단된 실행을 이어서 한다
    st = deck_file.stat()
    if not resume and (st.st_mtime, st.st_size) != (plan["deck_mtime"], plan["deck_size"]):
        raise SystemExit(tr("계획을 만든 뒤 덱이 바뀌었습니다. plan 부터 다시 실행해 주세요."))
    if any(deck_file.parent.glob("~$*")):
        raise SystemExit(tr("대상 폴더의 파일이 PowerPoint 에서 열려 있습니다. 닫고 다시 실행해 주세요."))

    tag_plan = {}
    for it in plan["items"]:
        for t in it["target"]:
            tag_plan[t["index"]] = {"SLIDE_ID": it["slide_id"], "REV": str(len(it["revs"])), "LIB_ID": plan["lib_id"],
                                    "CONTENT_HASH": t["h_full"], "TEXT_HASH": t["h_text"]}
    before = scan_deck(deck_file)["slides"]

    app, was_running = start_app()
    close_strays(app, "tagged.pptx")
    app = live_app(app)
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True)
    try:
        if resume:
            err = verify_tagged(deck_file, before, tag_plan)
            if err:
                raise SystemExit(tr("이어서 실행할 수 없습니다: 덱의 태그가 계획과 다릅니다 ({err})").format(err=err))
            print(tr("이어서 실행: 덱 태그 확인됨, 이미 등록된 {0}건은 건너뜀").format(len(registered)))
        else:
            backup = lib / "_backup" / time.strftime("%Y%m%d_%H%M%S") / deck_file.name
            backup.parent.mkdir(parents=True)
            shutil.copy2(deck_file, backup)
            print(tr("백업:"), backup)

            trial = TMP / "trial.pptx"
            shutil.copy2(deck_file, trial)
            write_tags(app, trial, tag_plan)
            err = verify_tagged(trial, before, tag_plan)
            if err:
                raise SystemExit(tr("임시 복사본 시험 실패 ({err}). 실제 덱은 수정하지 않았습니다.").format(err=err))
            print(tr("임시 복사본 시험 통과: 태그 {0}장, 내용 변화 없음").format(len(tag_plan)))

            write_tags(app, deck_file, tag_plan)
            err = verify_tagged(deck_file, before, tag_plan)
            if err:
                sl_put(backup, deck_file)
                raise SystemExit(tr("실제 덱 검증 실패 ({err}). 백업으로 되돌렸습니다.").format(err=err))
            print(tr("실제 덱 태그 기록 및 검증 완료: {0}").format(deck_file.name))
            sdb.log(db, "태그 기록", deck_path=plan["deck"], detail=tr("{0}장, 백업 {backup}").format(len(tag_plan), backup=backup))
            db.commit()

        work = TMP / "tagged.pptx"
        shutil.copy2(deck_file, work)
        problems = []
        for it in plan["items"]:
            if it["slide_id"] in registered:
                continue
            sid, n = it["slide_id"], len(it["revs"])
            out, thumb = lib / "slides" / f"{sid}.pptx", lib / "thumbs" / f"{sid}.png"
            app = live_app(app)
            extract_slide(app, work, it["target"][0]["index"], out, thumb=thumb)
            got = scan_retry(out)["slides"]
            if len(got) != 1 or got[0]["tags"].get("SLIDE_ID") != sid or got[0]["h_text"] != it["revs"][-1]["h_text"]:
                problems.append(sid)
            db.execute("INSERT INTO slides (slide_id, prefix, seq, title, current_rev, lib_id, file, thumb, created_at) VALUES (?,?,?,?,?,?,?,?,?)",
                       (sid, it["prefix"], it["seq"], it["title"], n, plan["lib_id"], f"slides/{sid}.pptx", f"thumbs/{sid}.png", sdb.now()))
            for r in it["revs"]:
                db.execute("INSERT INTO revisions VALUES (?,?,?,?,?,?,?,?,?)",
                           (sid, r["rev"], r["h_full"], r["h_text"], r["first_seen"], r["deck"], r["index"],
                            f"slides/{sid}.pptx" if r["rev"] == n else None, tr("초기 등록")))
            sdb.log(db, "등록", slide_id=sid, deck_path=plan["deck"], detail=f"Rev {n}")
            db.commit()
            print(f"  {sid:<14} Rev {n}  {it['title'][:40]}")
    finally:
        stop_app(app, was_running)

    skipped = sdb.rescan_usages(db, cfg)
    out = lib / tr("사용처.xlsx")
    sdb.export_where_used(db, out)
    print(tr("\n등록 {0}건 완료. 라이브러리 파일 검증 실패: {1}").format(len(plan['items']), problems or tr('없음')))
    print(tr("스캔 건너뜀:"), skipped or tr("없음"))
    print(tr("사용처 엑셀:"), out)


def history(cfg):
    plan = json.loads(plan_path(cfg).read_text(encoding="utf-8"))
    lib = Path(cfg["library_root"])
    folder = Path(cfg["scan_folders"][0])
    db = sdb.connect(cfg)
    todo = collections.defaultdict(list)   # 출처 덱 → [(슬라이드 ID, rev 정보)]
    for it in plan["items"]:
        for r in it["revs"][:-1]:
            todo[r["deck"]].append((it["slide_id"], r))
    TMP.mkdir(parents=True, exist_ok=True)
    app, was_running = start_app()
    done, problems = 0, []
    try:
        for deck, jobs in todo.items():
            copy = TMP / "history_src.pptx"
            shutil.copy2(folder / deck, copy)   # 옛 덱 원본은 열지 않는다
            for sid, r in jobs:
                out = lib / "slides" / "_history" / f"{sid}_r{r['rev']}.pptx"
                tags = {"SLIDE_ID": sid, "REV": str(r["rev"]), "LIB_ID": plan["lib_id"],
                        "CONTENT_HASH": r["h_full"], "TEXT_HASH": r["h_text"]}
                try:
                    app = live_app(app)
                    extract_slide(app, copy, r["index"], out, tags=tags)
                    got = scan_retry(out)["slides"]
                    if len(got) != 1 or got[0]["h_text"] != r["h_text"]:
                        raise RuntimeError(tr("추출한 내용이 계획과 다름"))
                    db.execute("UPDATE revisions SET file = ? WHERE slide_id = ? AND rev = ?",
                               (f"slides/_history/{out.name}", sid, r["rev"]))
                    db.commit()
                    done += 1
                    print(f"  {sid}_r{r['rev']}  ← {deck} #{r['index']}")
                except Exception as e:
                    problems.append((sid, r["rev"], f"{type(e).__name__}: {e}"))
            copy.unlink(missing_ok=True)
    finally:
        stop_app(app, was_running)
    sdb.export_where_used(db, lib / tr("사용처.xlsx"))
    print(tr("\n이전 Rev 보관 {done}건, 실패 {0}").format(problems or tr('없음'), done=done))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    cfg = sdb.load_config()
    cmd = sys.argv[1]
    if cmd == "plan":
        p = make_plan(cfg, sys.argv[2])
        print(tr("대상 덱: {0}").format(p['deck']))
        for it in p["items"]:
            idx = ",".join(str(t["index"]) for t in it["target"])
            print(f"  {it['slide_id']:<14} Rev {len(it['revs'])}  #{idx:<6} {it['title'][:44]}")
        print(tr("\n등록 {0}건, 태그 기록 {1}장, 이전 Rev {2}건").format(len(p['items']), sum(len(it['target']) for it in p['items']), sum(len(it['revs']) - 1 for it in p['items'])))
    elif cmd == "apply":
        apply(cfg)
    elif cmd == "history":
        history(cfg)
    elif cmd == "compact":
        compact_library(cfg)
