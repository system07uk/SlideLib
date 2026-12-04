"""덱 조합: 라이브러리 슬라이드를 골라 서식(템플릿) 파일 위에 새 PPT 를 만든다."""
import json
import shutil
from pathlib import Path

import register_initial as ri
import slidelib as sl
import slidelib_ppt as sp
from slidelib_scan import scan_deck
from slidelib_i18n import tr

PP_SAVE_AS_PPTX = 24


def build_deck(cfg, slide_ids, template, out, progress=None):
    """template 의 마스터를 서식으로 삼아 slide_ids 순서대로 새 덱을 만든다.

    template 원본은 열지 않고 임시 복사본을 쓴다. 템플릿에 들어 있던 슬라이드는 모두 지운다.
    넣은 슬라이드에는 태그가 따라오므로, 만든 덱은 스캔 폴더에 두면 바로 추적된다.
    """
    lib = Path(cfg["library_root"])
    template, out = Path(template), Path(out)
    missing = [sid for sid in slide_ids if not (lib / "slides" / f"{sid}.pptx").exists()]
    if missing:
        raise RuntimeError(tr("라이브러리 파일이 없습니다: {missing}").format(missing=missing))
    if not slide_ids:
        raise RuntimeError(tr("구성안에 슬라이드가 없습니다."))
    if any(q.name in ("~$" + out.name, "~$" + out.name[2:]) for q in out.parent.glob("~$*")):
        raise RuntimeError(tr("출력 파일이 PowerPoint 에서 열려 있습니다. 닫고 다시 실행해 주세요."))

    ri.TMP.mkdir(parents=True, exist_ok=True)
    base = ri.TMP / ("build_base" + template.suffix)
    shutil.copy2(template, base)
    app, was_running = ri.start_app()
    try:
        ri.close_strays(app, base.name)
        app = ri.live_app(app)
        pres = app.Presentations.Open(str(base), 0, 0, 0)
        try:
            for i in range(pres.Slides.Count, 0, -1):
                pres.Slides(i).Delete()
            for i in range(pres.SectionProperties.Count, 0, -1):
                pres.SectionProperties.Delete(i, False)
            size = (pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight)
            for n, sid in enumerate(slide_ids, start=1):
                if progress:
                    progress(n, len(slide_ids), sid)
                f = lib / "slides" / f"{sid}.pptx"
                pres.Slides.InsertFromFile(str(f), pres.Slides.Count, 1, 1)
                if sp.resized(f, size):   # 서식 파일과 크기가 달라 배치가 다시 계산됐다. 스캔이 "덱에서 고친 것"으로 보지 않게 표시해 둔다
                    pres.Slides(pres.Slides.Count).Tags.Add("CONTENT_HASH", sl.HASH_PENDING)
            pres.SaveAs(str(out), PP_SAVE_AS_PPTX)
        finally:
            pres.Close()
    finally:
        ri.stop_app(app, was_running)

    got = [s["tags"].get("SLIDE_ID") for s in ri.scan_retry(out)["slides"]]
    if got != list(slide_ids):
        raise RuntimeError(tr("만든 덱의 슬라이드 구성이 구성안과 다릅니다: {got}").format(got=got))
    return out


def save_recipe(path, name, template, slide_ids):
    Path(path).write_text(json.dumps({"name": name, "template": str(template), "slides": list(slide_ids)},
                                     ensure_ascii=False, indent=1), encoding="utf-8")


def load_recipe(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))
