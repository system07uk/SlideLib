"""폴더의 PPTX를 읽기 전용으로 스캔해 덱 간 중복(재활용) 슬라이드를 찾는다.

실행: python scan_folder.py <폴더> <결과.xlsx>
파일은 수정하지 않는다. OneDrive 온라인 전용 파일은 내려받지 않도록 건너뛴다.
"""
import collections
import os
import sys
import time
import zipfile
from pathlib import Path

from lxml import etree
from openpyxl import Workbook
from openpyxl.styles import Font

from slidelib_scan import NS, scan_deck
from slidelib_i18n import tr

ONLINE_ONLY = 0x400000  # FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS


def slide_info(z, part):
    """(제목, 글자 수, 그림 수, 숨김 여부)"""
    root = etree.fromstring(z.read(part))
    title = ""
    for sp in root.iterfind(".//p:sp", NS):
        ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is not None and ph.get("type") in ("title", "ctrTitle"):
            title = "".join(t.text or "" for t in sp.iterfind(".//a:t", NS)).strip()
            break
    texts = [t.text for t in root.iterfind(".//a:t", NS) if t.text and t.text.strip()]
    if not title and texts:
        title = "(제목없음) " + texts[0].strip()
    return title, sum(len(t) for t in texts), len(root.findall(".//p:pic", NS)), root.get("show") == "0"


def main(folder, out):
    folder = Path(folder)
    files = sorted(p for p in folder.rglob("*.pptx") if not p.name.startswith("~$"))
    decks, rows, skipped = [], [], []
    t0 = time.perf_counter()
    for p in files:
        rel = str(p.relative_to(folder))
        st = p.stat()
        if st.st_file_attributes & ONLINE_ONLY:
            skipped.append((rel, "온라인 전용"))
            continue
        try:
            scan = scan_deck(p)
            with zipfile.ZipFile(p) as z:
                for s in scan["slides"]:
                    title, chars, pics, hidden = slide_info(z, s["part"])
                    rows.append({"deck": rel, "index": s["index"], "title": title, "chars": chars, "pics": pics,
                                 "hidden": hidden, "h_full": s["h_full"], "h_text": s["h_text"],
                                 "slide_id": s["tags"].get("SLIDE_ID", "")})
            decks.append((rel, len(scan["slides"]), st.st_size / 1e6, time.strftime("%Y-%m-%d", time.localtime(st.st_mtime))))
        except Exception as e:  # 손상·암호 파일이 있어도 나머지는 계속 스캔
            skipped.append((rel, f"{type(e).__name__}: {e}"))
    elapsed = time.perf_counter() - t0

    # 내용이 거의 없는 슬라이드(빈 간지 등)는 중복 판정에서 뺀다
    groups = collections.defaultdict(list)
    for r in rows:
        if r["chars"] >= 10 or r["pics"]:
            groups[r["h_text"]].append(r)
    multi = {h: g for h, g in groups.items() if len({r["deck"] for r in g}) >= 2}

    wb = Workbook()
    bold = Font(bold=True)

    def sheet(ws, header, data, widths):
        ws.append(header)
        for c in ws[1]:
            c.font = bold
        for row in data:
            ws.append(row)
        for i, w in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = "A2"

    ws = wb.active
    ws.title = tr("덱 목록")
    reused = collections.Counter(r["deck"] for g in multi.values() for r in g)
    sheet(ws, [tr("덱"), tr("슬라이드 수"), tr("다른 덱과 겹치는 슬라이드 수"), tr("크기(MB)"), tr("수정일")],
          [(d, n, reused[d], round(mb, 1), m) for d, n, mb, m in decks], [70, 12, 26, 10, 12])

    ws = wb.create_sheet(tr("재활용 후보"))
    data = []
    ordered = sorted(multi.values(), key=lambda g: (-len({r["deck"] for r in g}), g[0]["title"]))
    for no, g in enumerate(ordered, start=1):
        n_decks = len({r["deck"] for r in g})
        same_layout = len({r["h_full"] for r in g}) == 1
        for r in sorted(g, key=lambda r: (r["deck"], r["index"])):
            data.append((no, n_decks, r["title"], r["deck"], r["index"], tr("숨김") if r["hidden"] else "",
                         tr("완전 동일") if same_layout else tr("배치만 다름")))
    sheet(ws, [tr("그룹"), tr("사용 덱 수"), tr("제목"), tr("덱"), tr("슬라이드 번호"), tr("숨김"), tr("일치 수준")], data, [8, 10, 50, 70, 12, 8, 12])

    ws = wb.create_sheet(tr("전체 슬라이드"))
    sheet(ws, [tr("덱"), tr("번호"), tr("제목"), tr("글자 수"), tr("그림 수"), tr("숨김"), tr("전체 해시"), tr("텍스트 해시"), "SLIDE_ID"],
          [(r["deck"], r["index"], r["title"], r["chars"], r["pics"], tr("숨김") if r["hidden"] else "", r["h_full"], r["h_text"], r["slide_id"])
           for r in rows], [70, 6, 50, 8, 8, 6, 18, 18, 10])

    if skipped:
        ws = wb.create_sheet(tr("건너뜀"))
        sheet(ws, [tr("파일"), tr("사유")], skipped, [80, 40])
    wb.save(out)

    sys.stdout.reconfigure(encoding="utf-8")
    print(tr("덱 {0}개, 슬라이드 {1}장, {elapsed:.1f}초, 건너뜀 {2}개 {skipped}").format(len(decks), len(rows), len(skipped), elapsed=elapsed, skipped=skipped))
    print(tr("내용 있는 슬라이드 {0}장 → 고유 내용 {1}종").format(sum(len(g) for g in groups.values()), len(groups)))
    print(tr("2개 이상 덱에서 쓰인 내용 {0}종 (해당 슬라이드 {1}장)").format(len(multi), sum(len(g) for g in multi.values())))
    dist = collections.Counter(len({r['deck'] for r in g}) for g in multi.values())
    print(tr("사용 덱 수 분포:"), dict(sorted(dist.items())))
    print(tr("배치까지 완전 동일한 그룹:"), sum(len({r['h_full'] for r in g}) == 1 for g in multi.values()))
    print(tr("\n[덱별] 슬라이드 수 / 다른 덱과 겹치는 수"))
    for d, n, mb, m in decks:
        print(f"  {n:>4} / {reused[d]:>4}  {m}  {d}")
    print(tr("\n[가장 많이 재활용된 내용 15개]"))
    for g in ordered[:15]:
        print(tr("  {0}개 덱  {1}").format(len({r['deck'] for r in g}), g[0]['title'][:50]))
    # 같은 제목인데 내용이 다른 것 = 개정 이력 후보
    by_title = collections.defaultdict(set)
    for r in rows:
        if (r["chars"] >= 10 or r["pics"]) and r["title"] and not r["title"].startswith("(제목없음)"):
            by_title[r["title"]].add(r["h_text"])
    variants = {t: v for t, v in by_title.items() if len(v) >= 2}
    print(tr("\n제목은 같고 내용이 다른 것(개정 이력 후보): 제목 {0}개").format(len(variants)))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
