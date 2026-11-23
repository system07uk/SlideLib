"""PowerPoint 없이 PPTX(ZIP/XML)를 직접 읽어 슬라이드 태그와 내용 해시를 구한다."""
import hashlib
import posixpath
import zipfile

from lxml import etree

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"p": NS_P, "a": NS_A, "r": NS_R}
R_ID = f"{{{NS_R}}}id"
R_EMBED = f"{{{NS_R}}}embed"


def _rels(z, part):
    """part의 관계 파일을 읽어 {rId: 대상 part 경로}를 돌려준다."""
    folder, name = posixpath.split(part)
    rels_part = posixpath.join(folder, "_rels", name + ".rels")
    if rels_part not in z.namelist():
        return {}
    out = {}
    for rel in etree.fromstring(z.read(rels_part)):
        if rel.get("TargetMode") == "External":
            continue
        target = rel.get("Target")
        if target.startswith("/"):
            out[rel.get("Id")] = target.lstrip("/")
        else:
            out[rel.get("Id")] = posixpath.normpath(posixpath.join(folder, target))
    return out


def _tags(z, root, rels):
    """p:custDataLst/p:tags 가 가리키는 tagN.xml 을 읽어 {이름: 값}으로 돌려준다."""
    tags = {}
    for ref in root.iterfind(".//p:custDataLst/p:tags", NS):
        part = rels.get(ref.get(R_ID))
        if part is None or part not in z.namelist():
            continue
        for tag in etree.fromstring(z.read(part)).iterfind("p:tag", NS):
            tags[tag.get("name")] = tag.get("val")
    return tags


def _hashes(z, root, rels):
    """(전체 해시, 텍스트·이미지 해시)를 돌려준다.

    전체 해시 = 텍스트 + 표 셀 + 이미지 + SmartArt·차트 내용 + 도형 위치·크기
    텍스트·이미지 해시 = 위에서 위치·크기를 뺀 것
    rId, 도형 이름·ID, 레이아웃·테마 참조, 노트, 전환은 넣지 않는다.
    """
    tree = root.find(".//p:cSld/p:spTree", NS)
    full, text = [], []
    if tree is None:
        return "", ""
    for el in tree.iter():
        if not isinstance(el.tag, str):
            continue
        q = etree.QName(el)
        if q.namespace != NS_A:
            continue
        name = q.localname
        if name == "off":
            full.append(f"off:{el.get('x')},{el.get('y')}")
        elif name == "ext" and el.get("cx") is not None:
            full.append(f"ext:{el.get('cx')},{el.get('cy')}")
        elif name == "tc":
            full.append("tc")
            text.append("tc")
        elif name == "p":
            # 런(a:r) 분할은 맞춤법 검사 등으로 달라질 수 있어 문단 단위로 합친다
            # 날짜·슬라이드 번호 같은 필드(a:fld)는 값이 저절로 바뀌므로 뺀다
            tok = "p:" + "".join(t.text or "" for t in el.iterfind(".//a:t", NS)
                                 if etree.QName(t.getparent()).localname != "fld")
            full.append(tok)
            text.append(tok)
        elif name == "blip" and el.get(R_EMBED):
            part = rels.get(el.get(R_EMBED))
            digest = hashlib.sha1(z.read(part)).hexdigest() if part in z.namelist() else "?"
            full.append("img:" + digest)
            text.append("img:" + digest)

    # SmartArt·차트는 내용이 슬라이드 XML 밖(별도 part)에 있다. rId 순서에 좌우되지 않게 정렬해서 붙인다.
    extra = []
    for part in rels.values():
        if part not in z.namelist():
            continue
        if "/diagrams/data" in part:
            texts = etree.fromstring(z.read(part)).iterfind(".//a:t", NS)
            extra.append("dgm:" + "|".join(t.text or "" for t in texts))
        elif "/charts/chart" in part:
            vals = etree.fromstring(z.read(part)).xpath("//*[local-name()='v' or local-name()='t']/text()")
            extra.append("chart:" + "|".join(vals))
    extra.sort()
    full += extra
    text += extra

    def h(tokens):
        return hashlib.sha1("\n".join(tokens).encode("utf-8")).hexdigest()[:16]

    return h(full), h(text)


def scan_deck(path):
    """덱 1개를 스캔한다.

    반환: {"deck_tags": {...}, "slides": [{"index", "part", "tags", "h_full", "h_text"}, ...]}
    슬라이드 순서는 ppt/presentation.xml 의 sldIdLst 순서를 따른다.
    """
    with zipfile.ZipFile(path) as z:
        pres_part = "ppt/presentation.xml"
        pres = etree.fromstring(z.read(pres_part))
        pres_rels = _rels(z, pres_part)
        slides = []
        for i, sld in enumerate(pres.iterfind("p:sldIdLst/p:sldId", NS), start=1):
            part = pres_rels[sld.get(R_ID)]
            root = etree.fromstring(z.read(part))
            rels = _rels(z, part)
            h_full, h_text = _hashes(z, root, rels)
            slides.append({
                "index": i,
                "part": part,
                "tags": _tags(z, root, rels),
                "h_full": h_full,
                "h_text": h_text,
            })
        return {"deck_tags": _tags(z, pres, pres_rels), "slides": slides}
