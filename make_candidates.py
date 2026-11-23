"""초기 등록 후보 엑셀을 만든다 (I-08: 중복 탐지 기반 일괄 등록).

실행: python make_candidates.py <결과.xlsx>
스캔 폴더는 프로젝트 루트의 slidelib_config.json 에서 읽는다. 덱 파일은 수정하지 않는다.

같은 제목의 내용 변형을 날짜순으로 묶어 하나의 계보(Rev 1 → Rev n)로 만든다.
  - 날짜: 폴더 이름의 YY_MMDD 를 우선하고, 없으면 파일 수정일
  - 같은 덱에 함께 들어 있는 두 슬라이드는 별개 장표로 본다 (같은 제목의 연속 장표)
  - 그 밖에는 본문 유사도가 가장 높은 계보에 붙인다
Rev 순서 = 그 변형이 처음 등장한 날짜순. 가장 늦게 등장한 변형이 최신본이 된다.
후보 = 2개 이상 덱에 걸쳐 쓰인 계보 + 최신화 대상 덱에 들어 있는 장표.
"""
import collections
import datetime
import difflib
import json
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
from scan_folder import ONLINE_ONLY, slide_info  # noqa: E402
from slidelib_scan import NS, _rels, scan_deck  # noqa: E402

# 간지 제목 → 접두어. 간지가 없는 덱의 슬라이드는 "공통"
SECTIONS = {"기획": "기획", "설계": "설계", "운영": "운영"}   # 예시. 자기 덱의 간지 제목에 맞게 고쳐 쓴다 (소문자로 적는다)
MIN_SIMILARITY = 0.5   # 이보다 낮으면 같은 제목이어도 다른 장표로 본다
LOW_CONFIDENCE = 0.7   # 이보다 낮게 이어진 계보는 사람이 확인


def sdb_target(cfg, folder):
    """첫 번째 교체 대상 폴더를 스캔 폴더 기준 상대 경로로 돌려준다 (설정에는 절대 경로로 적혀 있을 수 있다)."""
    t = (cfg.get("update_folders") or [""])[0]
    if t and Path(t).is_absolute() and Path(t).is_relative_to(folder):
        return str(Path(t).relative_to(folder))
    return t


def deck_date(rel, mtime):
    m = re.match(r"(\d\d)_(\d\d)(\d\d)", rel)
    if m:
        y, mo, d = (int(x) for x in m.groups())
        try:
            return datetime.date(2000 + y, mo, max(d, 1)), "폴더명"
        except ValueError:
            pass
    return datetime.date.fromtimestamp(mtime), "수정일"


def layout_name(z, part):
    lay = next((v for v in _rels(z, part).values() if "slideLayouts" in v), None)
    if lay is None:
        return ""
    return etree.fromstring(z.read(lay)).find("p:cSld", NS).get("name") or ""


def load(folder):
    rows = []
    for p in sorted(folder.rglob("*.pptx")):
        st = p.stat()
        if p.name.startswith("~$") or st.st_file_attributes & ONLINE_ONLY:
            continue
        try:
            scan = scan_deck(p)
            z = zipfile.ZipFile(p)
        except Exception:
            continue
        rel = str(p.relative_to(folder))
        date, date_src = deck_date(rel, st.st_mtime)
        section = "공통"
        with z:
            for s in scan["slides"]:
                title, chars, pics, hidden = slide_info(z, s["part"])
                root = etree.fromstring(z.read(s["part"]))
                # 유사도 비교용 본문에서도 날짜·번호 필드는 뺀다
                text = chr(10).join(t.text for t in root.iterfind(".//a:t", NS)
                                    if t.text and t.text.strip() and etree.QName(t.getparent()).localname != "fld")
                divider = "구역 머리글" in layout_name(z, s["part"]) or (title.lower() in SECTIONS and chars < 40 and not pics)
                if divider and title.lower() in SECTIONS:
                    section = SECTIONS[title.lower()]
                rows.append({"deck": rel, "mtime": st.st_mtime, "date": date, "date_src": date_src, "index": s["index"], "n": len(scan["slides"]),
                             "title": title, "chars": chars, "pics": pics, "hidden": hidden, "divider": divider,
                             "section": section, "text": text, "h_text": s["h_text"], "h_full": s["h_full"]})
    return rows


def build_lineages(rows):
    """내용(h_text) 단위로 모은 뒤, 같은 제목끼리 계보로 묶는다."""
    contents = collections.defaultdict(list)
    for r in rows:
        if r["chars"] >= 10 or r["pics"]:
            contents[r["h_text"]].append(r)
    by_title = collections.defaultdict(list)
    for inst in contents.values():
        rep = max(inst, key=lambda r: (r["date"], r["deck"], -r["index"]))
        by_title[rep["title"]].append({
            "inst": inst, "rep": rep, "decks": {r["deck"] for r in inst},
            "first": min(r["date"] for r in inst), "last": max(r["date"] for r in inst),
            "first_mtime": min(r["mtime"] for r in inst),   # 폴더 날짜가 같을 때의 순서 판별용
            "pos": rep["index"] / rep["n"], "sim": None,
        })

    lineages = []
    for title, items in by_title.items():
        if title.startswith("(제목없음)") or not title:
            lineages += [[c] for c in items]   # 제목이 없으면 묶을 근거가 없다
            continue
        clusters = []
        for c in sorted(items, key=lambda c: (c["first"], c["first_mtime"]), reverse=True):   # 최신 것부터
            best, best_key = None, None
            eligible = []
            for cl in clusters:
                if any(c["decks"] & m["decks"] for m in cl):
                    continue                    # 같은 덱에 함께 있으면 별개 장표
                oldest = cl[-1]
                sim = difflib.SequenceMatcher(None, c["rep"]["text"], oldest["rep"]["text"], autojunk=False).ratio()
                eligible.append((cl, sim))
                key = (round(sim, 1), -abs(c["pos"] - oldest["pos"]))   # 유사도가 비슷하면 덱 안 위치가 가까운 쪽
                if sim >= MIN_SIMILARITY and (best_key is None or key > best_key):
                    best, best_key, c_sim = cl, key, sim
            if best is None and len(eligible) == 1:
                # 크게 고쳐 써서 유사도는 낮지만, 같은 제목의 장표가 하나뿐이면 그 장표의 개정으로 본다 (신뢰도 낮음으로 표시됨)
                best, c_sim = eligible[0]
            if best is None:
                clusters.append([c])
            else:
                best[-1]["sim"] = c_sim   # 이 변형(더 최신)과 바로 이전 Rev 사이의 유사도
                best.append(c)
        lineages += clusters
    for cl in lineages:
        cl.reverse()   # Rev 1(가장 오래된 것) → Rev n(최신)
    return lineages


def main(out):
    cfg = json.loads((ROOT / "slidelib_config.json").read_text(encoding="utf-8"))
    folder = Path(cfg["scan_folders"][0])
    target = sdb_target(cfg, folder)
    rows = load(folder)
    def in_target(m):
        return bool(target) and any(d.startswith(target) for d in m["decks"])

    # 최신화 대상 덱에 들어 있는 장표는 아직 한 덱에서만 쓰였어도 후보에 넣는다 (앞으로 추적하기 위해)
    lineages = [cl for cl in build_lineages(rows)
                if len(set().union(*(m["decks"] for m in cl))) >= 2 or any(in_target(m) for m in cl)]

    def order(cl):
        rep = cl[-1]["rep"]
        return (not any(in_target(m) for m in cl), rep["section"], rep["deck"], rep["index"])

    wb = Workbook()
    ws = wb.active
    ws.title = "등록 후보"
    ws.append(["No", "등록(Y/N)", "접두어", "제목", "최신본이 있는 덱", "번호", "Rev 수", "사용 덱 수",
               "교체 대상 덱에 든 Rev", "판별 신뢰도", "비고", "개정 흐름 (날짜순)"])
    hist = wb.create_sheet("개정 이력")
    hist.append(["No", "Rev", "제목", "처음 나온 날짜", "마지막으로 쓰인 날짜", "날짜 근거", "쓰인 덱 수", "대표 덱", "번호",
                 "이전 Rev와의 유사도", "쓰인 덱 목록"])

    counts = collections.Counter()
    stats = collections.Counter()
    for no, cl in enumerate(sorted(lineages, key=order), start=1):
        latest = cl[-1]
        rep = latest["rep"]
        decks = set().union(*(m["decks"] for m in cl))
        sims = [m["sim"] for m in cl[1:]]
        notes, reg = [], "Y"
        if rep["divider"]:
            notes.append("간지 추정")
            reg = "N"
        if rep["index"] == 1 or rep["title"].replace(" ", "") in ("목차", "CONTENTS"):
            notes.append("표지·목차 추정")
            reg = "N"
        if len(cl) == 1:
            conf = "-"
        elif min(sims) >= LOW_CONFIDENCE:
            conf = "높음"
        else:
            conf = "낮음"
            notes.append("내용이 많이 바뀐 구간 있음: 같은 장표가 맞는지 확인")
        if any(a["last"] > b["first"] for a, b in zip(cl, cl[1:])):
            notes.append("새 Rev가 나온 뒤에도 이전 Rev가 다른 덱에서 계속 쓰임")
        if any(a["first"] == b["first"] for a, b in zip(cl, cl[1:])):
            notes.append("폴더 날짜가 같아 파일 수정일로 순서 판별")
        if any(m["rep"]["date_src"] == "수정일" for m in cl) and len(cl) > 1:
            notes.append("일부 날짜는 파일 수정일 기준")
        if rep["hidden"]:
            notes.append("최신본이 숨김 상태")
        tgt = [i for i, m in enumerate(cl, start=1) if in_target(m)]
        tgt_rev = "" if not tgt else f"r{tgt[-1]} 최신" if tgt[-1] == len(cl) else f"r{tgt[-1]} 구버전"
        counts[reg] += 1
        stats["multi_rev"] += len(cl) > 1
        stats["low"] += conf == "낮음"
        stats["target"] += bool(tgt)
        stats["target_old"] += "구버전" in tgt_rev
        flow = " → ".join(f"r{i} {m['first']:%y.%m.%d}" + (f"~{m['last']:%m.%d}" if m["last"] != m["first"] else "")
                         for i, m in enumerate(cl, start=1))
        ws.append([no, reg, rep["section"], rep["title"], rep["deck"], rep["index"], len(cl), len(decks),
                   tgt_rev, conf, " / ".join(notes), flow])
        for i, m in enumerate(cl, start=1):
            hist.append([no, i, m["rep"]["title"], m["first"].isoformat(), m["last"].isoformat(), m["rep"]["date_src"],
                         len(m["decks"]), m["rep"]["deck"], m["rep"]["index"],
                         round(m["sim"], 2) if m["sim"] is not None else "", "\n".join(sorted(m["decks"]))])

    head = PatternFill("solid", fgColor="DDDDDD")
    edit = PatternFill("solid", fgColor="FFF2CC")   # 사용자가 고치는 칸
    for sh in (ws, hist):
        for c in sh[1]:
            c.font = Font(bold=True)
            c.fill = head
        sh.freeze_panes = "E2"
        sh.auto_filter.ref = sh.dimensions
    for row in ws.iter_rows(min_row=2):
        row[1].fill = row[2].fill = edit
    for row in hist.iter_rows(min_row=2):
        row[10].alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCDEFGHIJKL", (5, 10, 11, 44, 50, 6, 8, 10, 14, 11, 44, 60)):
        ws.column_dimensions[col].width = w
    for col, w in zip("ABCDEFGHIJK", (5, 5, 44, 14, 16, 10, 10, 50, 6, 12, 60)):
        hist.column_dimensions[col].width = w
    dv = DataValidation(type="list", formula1='"Y,N"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(f"B2:B{ws.max_row}")

    info = wb.create_sheet("작성 방법")
    for line in ("노란 칸(등록, 접두어)만 고치면 됩니다. 등록 = Y 인 행만 라이브러리에 등록됩니다.",
                 "한 행 = 장표 하나의 계보입니다. 같은 제목의 내용 변형을 날짜순으로 묶어 Rev 1 → Rev n 으로 판별했습니다.",
                 "날짜는 폴더 이름의 YY_MMDD 를 우선하고, 폴더 이름에 날짜가 없으면 파일 수정일을 씁니다.",
                 "Rev 순서는 그 변형이 처음 등장한 날짜순이고, 가장 늦게 등장한 변형이 최신본(현재 Rev)이 됩니다. 이전 변형은 이력으로 보관하고, 옛 덱의 슬라이드에는 그 당시 Rev 를 기록합니다.",
                 "판별 신뢰도 '낮음' = 변형 사이에 내용이 많이 바뀐 구간이 있습니다. '개정 이력' 시트에서 같은 장표가 맞는지 확인해 주세요.",
                 "제목이 바뀐 개정은 이어 붙이지 못합니다(별개 행으로 나옵니다).",
                 "접두어는 최신본이 속한 간지로 제안했습니다. ID는 접두어별로 0001부터 매깁니다 (예: 기획-0001)."):
        info.append([line])
    info.column_dimensions["A"].width = 120
    wb.save(out)

    sys.stdout.reconfigure(encoding="utf-8")
    print(f"계보 {len(lineages)}건: 등록 Y {counts['Y']} / N {counts['N']}")
    print(f"Rev 2개 이상 {stats['multi_rev']}건 (신뢰도 낮음 {stats['low']}건) | 교체 대상 덱에 있는 계보 {stats['target']}건, 그중 구버전이 든 것 {stats['target_old']}건")
    print("Rev 수 분포:", dict(sorted(collections.Counter(len(cl) for cl in lineages).items())))


if __name__ == "__main__":
    main(sys.argv[1])
