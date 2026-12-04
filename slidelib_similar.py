"""SlideLib 비슷한 슬라이드 찾기: 글 유사도(임베딩 + 글자 단위 TF-IDF)와 덱에서 함께 쓰인 기록.

- 글 유사도 = 임베딩 0.7 + 글자 2~3자 TF-IDF 0.3 (각각 그 질의에 대한 표준점수로 맞춘 뒤 더한다).
  임베딩은 표기가 달라도 뜻이 같은 말(엑셀 ↔ Excel)을, 글자 TF-IDF 는 오타·띄어쓰기 차이를 잡는다.
- 임베딩 모델은 PC 에 내려받아 ONNX Runtime 으로 돌린다 (슬라이드 내용을 밖으로 보내지 않는다).
  모델이나 onnxruntime·tokenizers 가 없으면 글자 TF-IDF 와 함께 쓰인 기록만으로 찾는다.
- 벡터는 대장(slidelib.db)이 아니라 같은 폴더의 similar.db 에 따로 둔다. 대장은 읽기만 한다
  (스캔·등록 판별에 쓰는 대장을 이 기능이 건드리지 않게 하려는 것이다). similar.db 는 지워도 다시 만들어진다.

명령:  python slidelib_similar.py status | download | build | related <ID> | search <찾을 말> | roles
"""
import collections
import hashlib
import math
import os
import re
import sqlite3
import sys
import time
import urllib.request
import zipfile
from pathlib import Path
from slidelib_i18n import tr

try:
    import numpy as np
except ImportError:      # numpy 가 없으면 이 기능 전체를 쓰지 않는다
    np = None

# 임베딩 모델: intfloat/multilingual-e5-small 의 8비트 압축본 (MIT 라이선스, 384차원). 저장소의 특정 판에 묶고 해시로 확인한다
MODEL = {
    "name": "multilingual-e5-small-int8",
    "url": "https://huggingface.co/intfloat/multilingual-e5-small/resolve/614241f622f53c4eeff9890bdc4f31cfecc418b3/",
    "files": [  # (받을 곳, 저장할 이름, 크기, sha256)
        ("onnx/model_qint8_avx512_vnni.onnx", "model.onnx", 118346824, "dd476dd0c2514e9b9be83aeb3853fac0763e0bdf4a71645407587d77c48a2d88"),
        ("tokenizer.json", "tokenizer.json", 17082730, "0b44a9d7b51c3c62626640cda0e2c2f70fdacdc25bbbd68038369d14ebdf4c39"),
    ],
    "prefix": "query: ",     # 이 모델은 글 앞에 이 말을 붙여야 한다 (서로 견주는 용도는 양쪽 모두 query)
    "dim": 384,
    "max_tokens": 512,
}
W_EMBED = 0.7        # 글 유사도에서 임베딩의 몫 (나머지는 글자 TF-IDF). 실제 대장으로 재어 정한 값
Z_FULL = 10.0        # 글 유사도의 표준점수가 이만큼이면 100% 로 본다
W_TEXT = 0.65        # 최종 점수에서 글 유사도의 몫 (나머지는 함께 쓰임)
# 같은 장표로 보는 기준 (글자 TF-IDF 유사도): 제목이 같으면 0.5 이상, 제목이 달라도 0.9 이상. 실제 대장에서 제목이 같은데 따로 등록된 것의
# 절반이 0.85 이상(대부분 글이 똑같다)이고, 제목이 다른 가장 가까운 이웃은 절반이 0.4 이하였다
SAME_TITLED, SAME_ANY = 0.5, 0.9
# 덱 빌더의 '다음에 넣을 만한 것' 점수의 몫: 기준 장의 바로 뒤에 온 것, 기준 장과 가까이 쓰인 것, 구성안 전체와 함께 쓰인 것, 주제가 가까운 것
# 실제 덱 80개의 앞 1/3·2/3 을 구성안으로 놓고(그 덱은 기록에서 뺀 채) 재어 정했다: 실제 다음 장이 5위 안 56%, 10위 안 64%.
# 네 가지 중 하나만 쓰면 5위 안이 26~28% 였다
NEXT_WEIGHTS = (0.4, 0.3, 0.2, 0.1)

# 역할: 덱의 이야기에서 그 장이 맡는 자리 (이야기의 차례대로). (이름, 화면에 보이는 이름, 제목에 이 말이 있으면 그 역할로 제안)
# 영어 낱말은 낱말 단위로 본다 (\b): 'plan' 이 'explanation' 에 걸리지 않게
ROLES = [
    ("현황", "현황·배경", r"현황|배경|개요|as-is|실적|현재|취지|목적|소개|경과|\b(overview|background|introduction|context|at a glance|where we are)\b"),
    ("문제점", "문제점", r"문제|이슈|한계|원인|리스크|위험|애로|issue|pain|\b(problems?|challenges?|risks?|root causes?)\b"),
    ("대안", "대안·방안", r"방안|대안|개선|해결|대응|제안|전략|방향|to-be|구축|도입|\b(solutions?|proposals?|approach|strategy|options|improvements?|recommendations?)\b"),
    ("계획", "계획·일정", r"일정|계획|로드맵|마일스톤|스케줄|향후|schedule|roadmap|단계별|\b(plans?|timeline|milestones?|next steps|rollout|phases?)\b"),
    ("효과", "효과", r"효과|성과|roi|절감|기대|이점|장점|\b(benefits?|impact|results?|outcomes?|savings?)\b"),
    ("결론", "결론·요청", r"결론|요약|요청|의사결정|건의|맺음|summary|시사점|종합|\b(conclusions?|takeaways?|decisions?|wrap-up|key messages?)\b"),
    ("참고", "참고·부록", r"부록|별첨|참고|용어|appendix|faq|첨부|\b(references?|glossary|backup)\b"),
]
ROLES = [(name, tr(label), words) for name, label, words in ROLES]   # 보이는 이름은 지금 언어로 (이름 자체는 대장에 적는 값이라 그대로)
ROLE_LABEL = {name: label for name, label, _ in ROLES}
RULE_ORDER = ("참고", "결론", "효과", "계획", "문제점", "대안", "현황")   # 제목에 여러 말이 있을 때 먼저 보는 차례 ("개선 효과" → 효과)
# 이웃 투표로 제안하는 기준: 가장 가까운 15장 안에 사용자가 역할을 정한 슬라이드가 2장 이상 있고, 그중 한 역할이 60% 이상.
# 제목으로 본 역할은 투표에 넣지 않는다: 실제 대장에서 그것을 씨앗으로 쓰니 이야기와 무관한 장(매뉴얼의 화면 설명 등)에 엉뚱한 역할이 붙었다
VOTE_NEAR, VOTE_SHARE, VOTE_MIN = 15, 0.6, 2
SHAPES = ("표", "차트", "그림·화면", "글·도형")   # 형태: 파일에서 읽어 자동으로 정한다


def rule_role(title):
    """제목의 낱말로 본 역할. 없으면 None."""
    t = (title or "").replace("(제목없음)", "").lower()
    for name in RULE_ORDER:
        if re.search(next(p for n, _, p in ROLES if n == name), t):
            return name
    return None


_JOSA = re.compile(r"(으로써|으로서|에서의|으로의|에서는|에게서|으로|에서|에게|부터|까지|처럼|보다|이며|이고|이나|에는|에도|와의|과의|들의|들을|들이"
                   r"|은|는|이|가|을|를|의|에|와|과|도|만|로|들)$")
_STOP = set("및 등 수 것 위한 대한 통한 통해 관련 대해 있는 없는 하는 한다 합니다 있음 없음 필요 경우 이상 이하 현재 기준 사용 진행 완료 예정 확인 "
            "내용 사항 항목 구분 비고 the and for of to in is on with 제목없음 위해 따라 또는 그리고 따른 가능 계속".split())


def words_of(s):
    """키워드 후보가 될 낱말들 (조사를 떼고 소문자로)."""
    out = []
    for w in re.findall(r"[가-힣A-Za-z][가-힣A-Za-z0-9/\-]+", s or ""):
        w = w.lower()
        if len(w) >= 3 and re.search(r"[가-힣]$", w):
            w = _JOSA.sub("", w)
        if len(w) >= 2 and w not in _STOP:
            out.append(w)
    return out


def slide_shape(path):
    """라이브러리의 1장짜리 파일을 읽어 형태를 정한다: 표 / 차트 / 그림·화면 / 글·도형."""
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        part = next(n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
        xml = z.read(part).decode("utf-8", "ignore")
        rels_part = part.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
        rels = z.read(rels_part).decode("utf-8", "ignore") if rels_part in names else ""
    if "/charts/chart" in rels:
        return "차트"
    if xml.count("<a:tc>") + xml.count("<a:tc ") >= 6:
        return "표"
    chars = sum(len(t) for t in re.findall(r"<a:t>([^<]*)</a:t>", xml))
    if "<p:pic>" in xml and chars < 250:
        return "그림·화면"
    return "글·도형"


def model_dir(cfg=None):
    """모델을 두는 폴더. 설정의 model_dir, 없으면 이 PC 의 %LOCALAPPDATA%\\SlideLib\\models (OneDrive 로 동기화되지 않는 곳)."""
    if cfg and cfg.get("model_dir"):
        return Path(cfg["model_dir"])
    return Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "SlideLib" / "models" / MODEL["name"]


def model_ready(cfg=None):
    folder = model_dir(cfg)
    return all((folder / name).is_file() and (folder / name).stat().st_size == size for _, name, size, _ in MODEL["files"])


def runtime_ready():
    """임베딩을 돌릴 수 있는가 (numpy, onnxruntime, tokenizers)."""
    if np is None:
        return False
    try:
        import onnxruntime  # noqa: F401
        import tokenizers  # noqa: F401
    except ImportError:
        return False
    return True


def model_size():
    return sum(size for _, _, size, _ in MODEL["files"])


def download(cfg=None, progress=None, cancelled=None):
    """모델 파일을 내려받는다. progress(받은 바이트, 전체 바이트). 크기와 해시가 맞아야 제자리에 놓는다."""
    folder = model_dir(cfg)
    folder.mkdir(parents=True, exist_ok=True)
    total, got = model_size(), 0
    for remote, name, size, sha in MODEL["files"]:
        dest = folder / name
        if dest.is_file() and dest.stat().st_size == size:
            got += size
            continue
        part, h = folder / (name + ".part"), hashlib.sha256()
        req = urllib.request.Request(MODEL["url"] + remote, headers={"User-Agent": "SlideLib"})
        with urllib.request.urlopen(req, timeout=60) as r, open(part, "wb") as f:
            while True:
                if cancelled and cancelled():
                    f.close()
                    part.unlink(missing_ok=True)
                    raise SystemExit(tr("모델 받기를 멈췄습니다."))
                block = r.read(1 << 20)
                if not block:
                    break
                f.write(block)
                h.update(block)
                got += len(block)
                if progress:
                    progress(got, total)
        if part.stat().st_size != size or h.hexdigest() != sha:
            part.unlink(missing_ok=True)
            raise SystemExit(tr("받은 파일이 올바르지 않습니다: {name}").format(name=name))
        os.replace(part, dest)
    return folder


class Embedder:
    """글 → 벡터 (길이 1). 한 번 만들면 여러 스레드에서 embed 를 불러도 된다."""

    def __init__(self, cfg=None, threads=None):
        import onnxruntime as ort
        from tokenizers import Tokenizer
        folder = model_dir(cfg)
        self.tok = Tokenizer.from_file(str(folder / "tokenizer.json"))
        self.tok.enable_truncation(MODEL["max_tokens"])
        self.tok.enable_padding()
        opt = ort.SessionOptions()
        opt.intra_op_num_threads = threads or max(1, (os.cpu_count() or 2) // 2)   # PC 를 다 쓰지 않는다
        self.session = ort.InferenceSession(str(folder / "model.onnx"), opt, providers=["CPUExecutionProvider"])
        self.inputs = [i.name for i in self.session.get_inputs()]

    def embed(self, texts, batch=8):
        out = np.zeros((len(texts), MODEL["dim"]), dtype=np.float32)
        order = sorted(range(len(texts)), key=lambda i: len(texts[i]))   # 길이가 비슷한 것끼리 묶어야 빠르다
        for a in range(0, len(order), batch):
            part = order[a:a + batch]
            enc = self.tok.encode_batch([MODEL["prefix"] + texts[i] for i in part])
            ids = np.array([e.ids for e in enc], dtype=np.int64)
            mask = np.array([e.attention_mask for e in enc], dtype=np.int64)
            feed = {"input_ids": ids, "attention_mask": mask}
            if "token_type_ids" in self.inputs:
                feed["token_type_ids"] = np.zeros_like(ids)
            h = self.session.run(None, feed)[0]
            h = (h * mask[..., None]).sum(1) / mask.sum(1, keepdims=True)   # 평균 풀링
            out[part] = h / np.linalg.norm(h, axis=1, keepdims=True)
        return out


def doc_text(title, text, keywords="", memo=""):
    """슬라이드 한 장을 나타내는 글: 제목, 사용자가 붙인 키워드·메모, 본문."""
    title = (title or "").replace("(제목없음)", "").strip()
    head = " ".join(x for x in (title, (keywords or "").strip(), (memo or "").strip()) if x)
    return (head + "\n" + " ".join((text or "").split())).strip()


def grams(s):
    """글자 2~3자 조각 (낱말마다 앞뒤에 빈칸을 붙여 자른다). 오타가 한 글자 있어도 나머지 조각은 맞는다."""
    out = []
    for w in s.lower().split():
        w = " " + w + " "
        out += [w[i:i + 2] for i in range(len(w) - 1)]
        out += [w[i:i + 3] for i in range(len(w) - 2)]
    return out


def zscore(x):
    return (x - x.mean()) / (x.std() + 1e-9)


class Index:
    """라이브러리 전체의 유사도 색인. 대장을 읽어 만들고(읽기 전용), 벡터는 similar.db 에서 읽는다.

    만든 뒤에는 메모리의 배열만 쓰므로 related·search 는 어느 스레드에서 불러도 된다.
    """

    def __init__(self, cfg):
        self.cfg = cfg
        root = Path(cfg["library_root"]) / "_index"
        self.store = root / "similar.db"
        db = sqlite3.connect(root.joinpath("slidelib.db").as_uri() + "?mode=ro", uri=True, timeout=15)
        try:
            has_role = "role" in {r[1] for r in db.execute("PRAGMA table_info(slides)")}   # 화면이 한 번도 열지 않은 옛 대장에는 없다
            rows = db.execute("SELECT s.slide_id, s.title, s.text, s.keywords, s.memo, "
                              "(SELECT first_seen FROM revisions r WHERE r.slide_id = s.slide_id AND r.rev = s.current_rev), "
                              + ("s.role " if has_role else "NULL ") + "FROM slides s ORDER BY s.slide_id").fetchall()
            usages = db.execute("SELECT deck_path, slide_index, slide_id FROM usages WHERE slide_id IS NOT NULL "
                                "ORDER BY deck_path, slide_index").fetchall()
        finally:
            db.close()
        self.ids = [r[0] for r in rows]
        self.pos = {sid: i for i, sid in enumerate(self.ids)}
        self.docs = [doc_text(r[1], r[2], r[3], r[4]) for r in rows]
        self.titles = [" ".join((r[1] or "").replace("(제목없음)", "").split()).lower() for r in rows]
        self.dates = [r[5] or "" for r in rows]   # 현재 Rev 의 내용이 처음 나온 날
        self.roles = [r[6] or "" for r in rows]   # 사용자가 정한 역할 (없으면 빈 문자열)
        self.raw_titles = [r[1] or "" for r in rows]
        self.user_words = [{k.strip().lower() for k in (r[3] or "").split(",") if k.strip()} for r in rows]
        # 키워드 후보: 낱말마다 그것이 든 슬라이드 수, 그리고 여러 슬라이드의 제목에 나오는 낱말(주제를 나타낼 만한 말)
        self.doc_words = [collections.Counter(words_of(self.titles[k]) * 3 + words_of(r[2])) for k, r in enumerate(rows)]
        self.word_df = collections.Counter(w for c in self.doc_words for w in c)
        in_titles = collections.Counter(w for t in self.titles for w in set(words_of(t)))
        self.title_words = {w for w, k in in_titles.items() if k >= 2}
        self.shapes = {}   # ID → 형태 (load_shapes 가 채운다)
        self.sigs = [hashlib.sha1((MODEL["name"] + "\n" + d).encode("utf-8")).hexdigest()[:16] for d in self.docs]
        n = len(self.ids)
        # 글자 TF-IDF: 조각마다 (슬라이드, 무게)의 목록을 이어 붙여 둔다
        vocab, r_idx, c_idx, tf = {}, [], [], []
        for i, d in enumerate(self.docs):
            for g, k in collections.Counter(grams(d)).items():
                r_idx.append(i)
                c_idx.append(vocab.setdefault(g, len(vocab)))
                tf.append(k)
        self.vocab = vocab
        r_idx, c_idx = np.array(r_idx, dtype=np.int64), np.array(c_idx, dtype=np.int64)
        df = np.bincount(c_idx, minlength=len(vocab)) if n else np.zeros(0, dtype=np.int64)
        self.idf = np.log((1 + n) / (1 + df)) + 1
        w = (1 + np.log(np.array(tf, dtype=np.float64))) * self.idf[c_idx] if n else np.zeros(0)
        norm = np.sqrt(np.bincount(r_idx, w * w, minlength=n)) if n else np.zeros(0)
        w = w / np.maximum(norm[r_idx], 1e-12) if n else w
        order = np.argsort(c_idx, kind="stable")
        self.t_docs, self.t_w = r_idx[order], w[order].astype(np.float32)
        self.t_ptr = np.concatenate([[0], np.cumsum(df)])
        # 슬라이드마다의 (조각, 무게)도 둔다: 결과끼리 서로 견주어 같은 장표를 묶는 데 쓴다
        self.d_terms, self.d_w = c_idx, w.astype(np.float32)
        self.d_ptr = np.concatenate([[0], np.cumsum(np.bincount(r_idx, minlength=n))]) if n else np.zeros(1, dtype=np.int64)
        # 덱에서 함께 쓰인 기록: 덱마다 (번호, 슬라이드)
        self.decks = collections.defaultdict(list)
        for path, index, sid in usages:
            if sid in self.pos:
                self.decks[path].append((index, self.pos[sid]))
        self.in_decks = collections.defaultdict(set)   # 슬라이드 → 그것이 든 덱들
        for path, items in self.decks.items():
            for _, i in items:
                self.in_decks[i].add(path)
        # 벡터
        self.E = np.zeros((n, MODEL["dim"]), dtype=np.float32)
        self.has = np.zeros(n, dtype=bool)
        if self.store.exists():
            con = self._store()
            try:
                for sid, sig, v in con.execute("SELECT slide_id, sig, v FROM vec WHERE model = ?", (MODEL["name"],)):
                    i = self.pos.get(sid)
                    if i is not None and self.sigs[i] == sig and len(v) == MODEL["dim"] * 4:
                        self.E[i] = np.frombuffer(v, dtype=np.float32)
                        self.has[i] = True
            finally:
                con.close()

    def _store(self):
        con = sqlite3.connect(self.store, timeout=15)
        con.execute("CREATE TABLE IF NOT EXISTS vec (slide_id TEXT PRIMARY KEY, sig TEXT, model TEXT, v BLOB)")
        return con

    def load_shapes(self, cancelled=None):
        """슬라이드마다의 형태를 라이브러리 파일에서 읽는다. 파일이 바뀌지 않았으면 similar.db 에 적어 둔 것을 쓴다."""
        folder = Path(self.cfg["library_root"]) / "slides"
        con = self._store()
        try:
            con.execute("CREATE TABLE IF NOT EXISTS shape (slide_id TEXT PRIMARY KEY, stamp TEXT, kind TEXT)")
            known = {sid: (stamp, kind) for sid, stamp, kind in con.execute("SELECT slide_id, stamp, kind FROM shape")}
            fresh = []
            for sid in self.ids:
                if cancelled and cancelled():
                    break
                try:
                    st = (folder / f"{sid}.pptx").stat()
                except OSError:
                    continue
                stamp = f"{st.st_mtime_ns}:{st.st_size}"
                if known.get(sid, ("", ""))[0] == stamp:
                    self.shapes[sid] = known[sid][1]
                    continue
                try:
                    self.shapes[sid] = slide_shape(folder / f"{sid}.pptx")
                except Exception:   # 읽지 못하는 파일(온라인 전용, 깨짐)은 형태 없이 둔다
                    continue
                fresh.append((sid, stamp, self.shapes[sid]))
            con.executemany("INSERT OR REPLACE INTO shape VALUES (?,?,?)", fresh)
            con.executemany("DELETE FROM shape WHERE slide_id = ?", [(sid,) for sid in known if sid not in self.pos])
            con.commit()
        finally:
            con.close()
        return self.shapes

    def guess_roles(self):
        """역할이 정해지지 않은 슬라이드의 역할 제안 {ID: (역할, 근거)}.
        근거: '제목' = 제목의 낱말, '이웃' = 내용이 가까운 슬라이드들에 사용자가 정해 둔 역할 (정해 둘수록 제안이 늘어난다)."""
        out = {}
        confirmed = {i: role for i, role in enumerate(self.roles) if role and self.has[i]}
        rest = [i for i in range(len(self.ids)) if not self.roles[i] and self.has[i]]
        if rest and len(confirmed) >= VOTE_MIN:
            near = np.array(sorted(confirmed))
            close = self.E[rest] @ self.E.T
            for row, i in enumerate(rest):
                close[row, i] = -1
                cut = np.partition(close[row], -VOTE_NEAR)[-VOTE_NEAR]   # 15번째로 가까운 슬라이드의 값
                votes = collections.Counter(confirmed[int(k)] for k in near[close[row, near] >= cut])
                total = sum(votes.values())
                if total >= VOTE_MIN:
                    role, top = votes.most_common(1)[0]
                    if top / total >= VOTE_SHARE:
                        out[self.ids[i]] = (role, "이웃")
        for i, sid in enumerate(self.ids):   # 가까운 이웃에 정해 둔 것이 없으면 제목의 낱말로
            if not self.roles[i] and sid not in out:
                role = rule_role(self.raw_titles[i])
                if role:
                    out[sid] = (role, "제목")
        return out

    def keywords_for(self, sid, count=6):
        """그 슬라이드에 붙일 만한 키워드 후보: 이 슬라이드에 유독 많이 나오면서, 다른 슬라이드의 제목에도 쓰이는 낱말. 이미 붙인 것은 뺀다."""
        i = self.pos.get(sid)
        if i is None:
            return []
        n = len(self.ids)
        score = {w: (1 + math.log(k)) * math.log(n / self.word_df[w]) for w, k in self.doc_words[i].items()
                 if w in self.title_words and 3 <= self.word_df[w] <= max(3, n * 0.12) and w not in self.user_words[i]}
        return [w for w, _ in sorted(score.items(), key=lambda x: -x[1])[:count]]

    def pending(self):
        """벡터가 없거나 글이 바뀌어 다시 만들어야 하는 슬라이드의 수."""
        return int((~self.has).sum())

    def embed_pending(self, embedder, progress=None, cancelled=None, chunk=32):
        """아직 없는 벡터를 만들어 similar.db 에 적는다. progress(한 것, 전체). 멈춰도 한 만큼은 남는다."""
        todo = [i for i in range(len(self.ids)) if not self.has[i]]
        if not todo:
            return 0
        con = self._store()
        done = 0
        try:
            con.execute("DELETE FROM vec WHERE model != ?", (MODEL["name"],))
            for a in range(0, len(todo), chunk):
                if cancelled and cancelled():
                    break
                part = todo[a:a + chunk]
                vecs = embedder.embed([self.docs[i] for i in part])
                con.executemany("INSERT OR REPLACE INTO vec VALUES (?,?,?,?)",
                                [(self.ids[i], self.sigs[i], MODEL["name"], vecs[k].tobytes()) for k, i in enumerate(part)])
                con.commit()
                self.E[part] = vecs
                self.has[part] = True
                done += len(part)
                if progress:
                    progress(done, len(todo))
            # 라이브러리에서 없어진 슬라이드의 벡터는 지운다
            gone = [sid for (sid,) in con.execute("SELECT slide_id FROM vec") if sid not in self.pos]
            con.executemany("DELETE FROM vec WHERE slide_id = ?", [(sid,) for sid in gone])
            con.commit()
        finally:
            con.close()
        return done

    # ---------- 점수 ----------

    def _tfidf(self, text):
        """글 하나와 모든 슬라이드의 글자 TF-IDF 유사도."""
        score = np.zeros(len(self.ids), dtype=np.float32)
        q = [(self.vocab[g], k) for g, k in collections.Counter(grams(text)).items() if g in self.vocab]
        if not q:
            return score
        qw = np.array([(1 + math.log(k)) * self.idf[t] for t, k in q])
        qw = qw / np.linalg.norm(qw)
        for (t, _), v in zip(q, qw):
            a, b = self.t_ptr[t], self.t_ptr[t + 1]
            score[self.t_docs[a:b]] += v * self.t_w[a:b]
        return score

    def text_scores(self, text, vec=None):
        """글 유사도 0~1 (모든 슬라이드에 대해). vec = 그 글의 임베딩 (없으면 글자 TF-IDF 만)."""
        z = zscore(self._tfidf(text))
        if vec is not None and self.has.any():
            e = self.E @ vec
            ze = np.zeros_like(e)
            ze[self.has] = zscore(e[self.has])
            # 벡터가 아직 없는 슬라이드는 글자 점수만으로
            z = np.where(self.has, W_EMBED * ze + (1 - W_EMBED) * z, z)
        return np.clip(z / Z_FULL, 0, 1)

    def co_usage(self, i, skip=None):
        """슬라이드 i 와 덱에서 함께 쓰인 정도 0~1, 함께 든 덱 수, 바로 뒤에 온 횟수 (모든 슬라이드에 대해).

        같은 덱 안에서도 가까이 놓인 것을 더 쳐 준다 (바로 옆 = 1, 5장 떨어지면 0.5). 덱 하나에서만 함께 쓰인 것은 근거가 약하므로 낮게 본다.
        """
        n = len(self.ids)
        near, together, after = np.zeros(n, dtype=np.float32), np.zeros(n, dtype=np.int32), np.zeros(n, dtype=np.int32)
        for path in self.in_decks.get(i, ()):
            if path == skip:   # (재어 볼 때) 그 덱은 없는 셈 친다
                continue
            items = self.decks[path]
            mine = [index for index, j in items if j == i]
            best, follows = {}, set()
            for index, j in items:
                if j == i:
                    continue
                dist = min(abs(index - m) for m in mine)
                best[j] = min(best.get(j, 10 ** 9), dist)
                if any(index - m == 1 for m in mine):
                    follows.add(j)
            for j, dist in best.items():
                near[j] += 1 / (1 + (dist - 1) / 4)
                together[j] += 1
            for j in follows:
                after[j] += 1
        mine = len(self.in_decks.get(i, ())) - (skip in self.in_decks.get(i, ()))
        if not hasattr(self, "deck_counts"):
            self.deck_counts = np.array([len(self.in_decks.get(j, ())) for j in range(n)], dtype=np.float32)
        theirs = self.deck_counts
        return near / (np.sqrt(mine * theirs) + 1), together, after

    def same_groups(self, items):
        """슬라이드들(색인 번호)을 같은 장표끼리 묶는다: 따로 등록됐지만 글이 거의 같은 것. 반환: 묶음 번호의 목록 (items 와 같은 순서)."""
        k = len(items)
        cols, inverse = np.unique(np.concatenate([self.d_terms[self.d_ptr[i]:self.d_ptr[i + 1]] for i in items]), return_inverse=True)
        m, at = np.zeros((k, len(cols)), dtype=np.float32), 0
        for row, i in enumerate(items):
            size = int(self.d_ptr[i + 1] - self.d_ptr[i])
            m[row, inverse[at:at + size]] = self.d_w[self.d_ptr[i]:self.d_ptr[i + 1]]
            at += size
        close = m @ m.T
        group = list(range(k))

        def root(a):
            while group[a] != a:
                group[a] = group[group[a]]
                a = group[a]
            return a

        for a in range(k):
            for b in range(a + 1, k):
                titled = self.titles[items[a]] and self.titles[items[a]] == self.titles[items[b]]
                if close[a, b] >= (SAME_TITLED if titled else SAME_ANY):
                    group[root(b)] = root(a)
        return [root(a) for a in range(k)]

    def related(self, sid, count=60, floor=0.12, collapse=True):
        """그 슬라이드와 비슷하거나 함께 쓰이는 슬라이드.
        반환: ([(ID, 점수, {'text': 글 유사도 %, 'decks': 함께 든 덱 수, 'after': 바로 뒤에 온 횟수, 'same': [묶여서 숨긴 ID]})], 기준과 같은 장표라 숨긴 ID 들)

        collapse: 따로 등록됐지만 같은 장표인 것(글이 거의 같은 것)은 가장 최근 것 하나만 남긴다. 기준 슬라이드와 같은 장표는 결과에서 뺀다.
        """
        i = self.pos.get(sid)
        if i is None:
            return [], []
        text = self.text_scores(self.docs[i], self.E[i] if self.has[i] else None)
        co, together, after = self.co_usage(i)
        score = W_TEXT * text + (1 - W_TEXT) * np.minimum(1, co)
        score[i] = -1
        order = [int(j) for j in np.argsort(-score)[:count * 4 if collapse else count] if score[j] >= floor]
        why = lambda j: {"text": int(round(float(text[j]) * 100)), "decks": int(together[j]), "after": int(after[j]), "same": []}
        if not collapse or not order:
            return [(self.ids[j], float(score[j]), why(j)) for j in order], []
        items = [i] + order
        groups = collections.defaultdict(list)
        for j, g in zip(items, self.same_groups(items)):
            groups[g].append(j)
        found, base_same = [], []
        for members in groups.values():
            if i in members:   # 기준과 같은 장표
                base_same = [self.ids[j] for j in members if j != i]
                continue
            keep = max(members, key=lambda j: (self.dates[j], score[j]))   # 가장 최근 것
            w = why(max(members, key=lambda j: score[j]))   # 까닭은 묶음에서 가장 가까운 것의 것
            w["same"] = [self.ids[j] for j in members if j != keep]
            found.append((self.ids[keep], float(max(score[j] for j in members)), w))
        found.sort(key=lambda r: -r[1])
        return found[:count], base_same

    def next_for(self, recipe, anchor=None, roles=None, want=None, count=40, weights=NEXT_WEIGHTS, skip=None):
        """덱 빌더: 지금까지 담은 구성안(recipe: ID 목록) 다음에 넣을 만한 슬라이드.

        anchor = 이 슬라이드의 다음 장을 찾는다 (없으면 구성안의 마지막 장). roles = {ID: 역할} (화면이 아는 역할: 정한 것 + 제안),
        want = 이 역할인 것만. 반환: [(ID, 점수, {'after': 기준 장의 바로 뒤에 온 횟수, 'decks': 구성안의 장들과 함께 든 덱 수(가장 많은 것),
        'text': 구성안의 주제와 가까운 정도 %, 'role': 역할, 'same': [묶여서 숨긴 ID]})]
        점수 = 기준 장의 바로 뒤 + 기준 장과 가까이 쓰임 + 구성안 전체와 함께 쓰임 + 주제가 가까움. 이미 담은 것과 같은 장표는 뺀다.
        """
        inside = [self.pos[sid] for sid in recipe if sid in self.pos]
        if not inside:
            return []
        n = len(self.ids)
        a = self.pos.get(anchor, inside[-1])
        near_a, _, after = self.co_usage(a, skip)
        co, together = np.zeros(n, dtype=np.float32), np.zeros(n, dtype=np.int32)
        for i in dict.fromkeys(inside[-40:]):
            c, t, _ = self.co_usage(i, skip)
            co += np.minimum(1, c)
            together = np.maximum(together, t)
        co /= len(dict.fromkeys(inside[-40:]))
        have = [i for i in inside if self.has[i]]
        if have:   # 구성안의 주제: 담은 장들의 벡터 평균과 가까운 정도
            center = self.E[have].mean(0)
            e = self.E @ (center / (np.linalg.norm(center) + 1e-9))
            topic = np.zeros(n, dtype=np.float32)
            topic[self.has] = np.clip(zscore(e[self.has]) / 4, 0, 1)
        else:
            topic = np.clip(zscore(self._tfidf(" ".join(self.docs[i] for i in inside)[:20000])) / 4, 0, 1)
        w_after, w_near, w_co, w_topic = weights
        score = w_after * np.minimum(1, after / 2) + w_near * np.minimum(1, near_a) + w_co * np.minimum(1, co * 2) + w_topic * topic
        score[inside] = -1
        role_of = [(roles or {}).get(sid, "") for sid in self.ids] if roles or want else None
        if want:
            score[[j for j in range(n) if role_of[j] != want]] = -1
        order = [int(j) for j in np.argsort(-score)[:count * 4] if score[j] > 0.02]
        if not order:
            return []
        items = list(dict.fromkeys(inside)) + order
        groups = collections.defaultdict(list)
        for j, g in zip(items, self.same_groups(items)):
            groups[g].append(j)
        taken, found = set(inside), []
        for members in groups.values():
            if taken & set(members):   # 이미 담은 것과 같은 장표
                continue
            keep = max(members, key=lambda j: (self.dates[j], score[j]))
            best = max(members, key=lambda j: score[j])
            found.append((self.ids[keep], float(score[best]),
                          {"after": int(after[best]), "decks": int(together[best]), "text": int(round(float(topic[best]) * 100)),
                           "role": role_of[keep] if role_of else "", "same": [self.ids[j] for j in members if j != keep]}))
        found.sort(key=lambda r: -r[1])
        return found[:count]

    def search(self, query, embedder=None, count=80, floor=0.3):
        """찾을 말과 뜻이 가까운 슬라이드. [(ID, 글 유사도 0~1)]"""
        query = " ".join(query.split())
        if not query:
            return []
        vec = embedder.embed([query])[0] if embedder is not None else None
        text = self.text_scores(query, vec)
        order = np.argsort(-text)[:count]
        return [(self.ids[j], float(text[j])) for j in order if text[j] >= floor]


def next_why(why):
    """덱 빌더 추천의 까닭을 짧은 글로."""
    parts = []
    if why["after"]:
        parts.append(tr("바로 뒤 {0}번").format(why['after']))
    if why["decks"]:
        parts.append(tr("같은 덱 {0}곳").format(why['decks']))
    if why["text"] >= 40 or not parts:
        parts.append(tr("주제 {0}%").format(why['text']))
    if why.get("same"):
        parts.append(tr("같은 장표 +{0}").format(len(why['same'])))
    return " · ".join(parts)


def why_text(why):
    """추천한 까닭을 짧은 글로."""
    parts = []
    if why["text"] >= 25:
        parts.append(tr("내용 {0}%").format(why['text']))
    if why["after"]:
        parts.append(tr("바로 뒤 {0}번").format(why['after']))
    elif why["decks"]:
        parts.append(tr("같은 덱 {0}곳").format(why['decks']))
    if why.get("same"):
        parts.append(tr("같은 장표 +{0}").format(len(why['same'])))
    return " · ".join(parts) or tr("내용 {0}%").format(why['text'])


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import slidelib_db as sdb
    cfg = sdb.load_config()
    cmd = sys.argv[1] if len(sys.argv) > 1 else "status"
    if np is None:
        raise SystemExit(tr("numpy 가 없습니다."))
    if cmd == "download":
        download(cfg, lambda got, total: print(f"\r{got / 1e6:.0f} / {total / 1e6:.0f} MB", end="", flush=True))
        print(tr("\n받았습니다:"), model_dir(cfg))
        return
    t0 = time.time()
    index = Index(cfg)
    print(tr("슬라이드 {0} · 색인 {1:.1f}초 · 벡터 없는 것 {2} · 모델 {3} · 실행 도구 {4}").format(len(index.ids), time.time() - t0, index.pending(), tr('있음') if model_ready(cfg) else tr('없음'), tr('있음') if runtime_ready() else tr('없음')))
    embedder = Embedder(cfg) if model_ready(cfg) and runtime_ready() else None
    if cmd == "build" and embedder:
        t0 = time.time()
        n = index.embed_pending(embedder, lambda done, total: print(f"\r{done} / {total}", end="", flush=True))
        print(tr("\n벡터 {n}개 · {0:.0f}초").format(time.time() - t0, n=n))
    elif cmd == "related":
        db = sdb.connect(cfg)
        title = dict(db.execute("SELECT slide_id, title FROM slides"))
        print(sys.argv[2], title.get(sys.argv[2]))
        found, base_same = index.related(sys.argv[2], 15)
        print(tr("  기준과 같은 장표:"), ", ".join(base_same) or tr("없음"))
        for sid, score, why in found:
            print(f"  {score:.2f}  {sid}  {why_text(why)}  |  {title[sid]}")
    elif cmd == "roles":
        db = sdb.connect(cfg)
        title = dict(db.execute("SELECT slide_id, title FROM slides"))
        guess = index.guess_roles()
        shapes = index.load_shapes()
        print(tr("역할 제안"), len(guess), dict(collections.Counter(f"{r}/{how}" for r, how in guess.values())))
        print(tr("형태"), dict(collections.Counter(shapes.values())))
        import random
        random.seed(5)
        for sid in random.sample(sorted(guess), min(30, len(guess))):
            print(f"  {guess[sid][0]:4} {guess[sid][1]}  {shapes.get(sid, '-'):6}  {title[sid][:44]}  →  {', '.join(index.keywords_for(sid))}")
    elif cmd == "search":
        db = sdb.connect(cfg)
        title = dict(db.execute("SELECT slide_id, title FROM slides"))
        for sid, score in index.search(" ".join(sys.argv[2:]), embedder, 15, 0):
            print(f"  {score:.2f}  {sid}  |  {title[sid]}")


if __name__ == "__main__":
    main()
