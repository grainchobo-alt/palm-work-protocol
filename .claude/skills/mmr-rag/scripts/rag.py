"""MMR 문서 검색(RAG 검색 단계) — 청킹 · 로컬 임베딩 · BM25 · 하이브리드 · 평가.

모든 처리는 PC 안에서만 함(사내 자료). 임베딩 모델은 최초 1회 Hugging Face에서 내려받아 로컬 캐시로 실행함.

사용법 (프로젝트 .venv 파이썬으로 실행)
  python rag.py build [--rebuild]                       mmr.db 문서 → 청크 → 임베딩 (변경분만 추가 계산)
  python rag.py search "칼리만탄 CPO 품질 클레임" [-k 8] [--month 2026-09] [--dept Commercial] [--kind 원본|한글요약]
                       [--mode smart|hybrid|dense|bm25] [--summary 2]
  python rag.py eval <eval.jsonl> [--out <보고서.md>] [-k 10]   검색 성능 평가 (Hit@k, MRR, nDCG, Recall)
  python rag.py stats                                    색인 현황

저장 위치: <프로젝트>/data/mmr/rag/ (chunks.jsonl, emb.npy, cache.npz, meta.json) — Git 제외
"""
import argparse
import hashlib
import json
import math
import os
import re
import sqlite3
import sys
import time
from collections import Counter, defaultdict
from pathlib import Path

import numpy as np

PROJECT = Path(__file__).resolve().parents[4]
DB = PROJECT / "data" / "mmr" / "mmr.db"
OUT = PROJECT / "data" / "mmr" / "rag"
MODEL = "intfloat/multilingual-e5-small"   # 다국어(한·영·인니), 384차원, 약 470MB
CHUNK_CHARS = 900                           # 청크 최대 길이(문자)
OVERLAP_CHARS = 150                         # 인접 청크 겹침
MIN_CHARS = 40                              # 이보다 짧은 청크는 버림(표지·간지 등)
RRF_K = 60                                  # Reciprocal Rank Fusion 상수
CAND = 200                                  # 하이브리드 결합 전 각 방식 후보 수
BM25_W = 0.3                                # smart 모드: 키워드 순위 가중(표 형태 PDF 텍스트에서 잡음이 커 낮춤)
ROUTE_TOP = 6                               # smart 모드: 요약 청크 상위 몇 개로 (월, 분과) 범위를 정할지
ROUTE_PAIRS = 3                             # smart 모드: 범위로 삼을 (월, 분과) 쌍 수

# ------------------------------------------------------------------ 질의 이해 (월·분과 추론, 한→영·인니 용어 확장)
MONTH_RE = re.compile(r"(\d{1,2})\s*월")
RECENT_RE = re.compile(r"최근|이번\s*달|현재|지금|최신")
DEPT_PAT = [  # 분과 추론(약한 단서이므로 순위 가산에만 사용, 필터로 쓰지 않음)
    ("MCR", r"MCR|원가 보고서|월간 원가"), ("A&CI", r"A&CI|ACI"), ("R&D", r"R&D|연구|센서스|엘니뇨|엘 니뇨"),
    ("IA", r"내부감사|\bIA\b|감사 지적|감사 권고|조치율"), ("Procurement", r"구매|조달|리드타임|발주|PR→PO|예산 단가"),
    ("Sustainability", r"RSPO|ISPO|지속가능|K3|안전|사고|빈도율|강도율|NC|HCV"), ("Seed Commercial", r"종자|묘목|Seed|점유율"),
    ("Commercial", r"CPO 판|판가|클레임|트럭|운송|PK 출하|판매 보고|재고"),
    ("CA·Legal·Plasma", r"HGU|토지|플라즈마|Plasma|Legal|CSR|경찰|보보|집단 수확"),
    ("Engineering", r"Engineering|엔지니어링|공장 처리|가동률|정비|처리능력|KER|OER"),
    ("Operational Estate", r"Estate|FFB 생산|시비|Upkeep|OMS|농장|원가"), ("HR", r"\bHR\b|인사|충원|직원")]
CORE_TERMS = {  # 도메인 일반 용어(한국어 → 영어·인니어). 평가 질문과 무관하게 작성
    "착유율": ["OER", "oil extraction rate"], "핵추출률": ["KER"], "커널": ["kernel", "KER"], "산도": ["FFA", "free fatty acid", "asam lemak bebas"],
    "유리지방산": ["FFA"], "클레임": ["claim", "klaim"], "운송 손실": ["transport loss", "susut"], "트럭": ["truck"], "비료": ["fertilizer", "pupuk"],
    "시비": ["manuring", "pemupukan", "fertilizer"], "산불": ["fire", "kebakaran", "karhutla", "hotspot"], "헬기": ["helicopter", "helikopter"],
    "구매": ["procurement", "pembelian"], "입고": ["goods receipt", "GR"], "원가": ["cost", "biaya"], "유지관리비": ["upkeep"], "예산": ["budget", "RKAP"],
    "누계": ["YTD", "to date"], "달성률": ["achievement"], "재고": ["stock", "inventory"], "외부 매입": ["third party", "external"],
    "외부 FFB": ["third party FFB", "external FFB"], "플라즈마": ["plasma"], "협동조합": ["koperasi"], "집단 수확": ["panen massal", "mass harvest"],
    "인계": ["serah terima", "take over"], "토지": ["lahan", "land"], "경작권": ["HGU"], "인증": ["RSPO", "ISPO", "certification", "sertifikasi"],
    "사고": ["accident", "kecelakaan"], "빈도율": ["frequency rate", "FR"], "강도율": ["severity rate", "SR"], "감사": ["audit"], "지적": ["finding", "temuan"],
    "조치율": ["tindak lanjut", "follow up"], "종자": ["seed", "benih"], "묘목": ["seedling", "bibit"], "점유율": ["market share"], "미수": ["receivable", "piutang"],
    "수확인력": ["harvester", "tenaga panen"], "공장": ["mill", "PKS", "pabrik"], "처리량": ["throughput", "processing"], "엘니뇨": ["El Nino"],
    "강우": ["rainfall", "curah hujan"], "센서스": ["census", "sensus"], "전망": ["forecast", "outlook"], "손실": ["losses", "loss"], "폐수": ["effluent", "limbah"],
    "폐기": ["write off"], "승계": ["succession"], "충원": ["manpower", "headcount"], "입찰": ["tender"], "청구": ["invoice"], "회수": ["collection", "payment"],
    "수마트라": ["Sumatera", "Sumatra", "Sumsel"], "칼리만탄": ["Kalimantan", "Kalbar", "Kalteng"], "생산": ["production", "produksi"], "수확": ["harvest", "panen"],
    "판가": ["price", "harga"], "판매": ["sales", "penjualan"], "리드타임": ["lead time"], "계약업체": ["contractor", "kontraktor"],
    "중장비": ["heavy equipment", "alat berat"], "경유": ["diesel", "solar"], "경찰": ["police", "polsek"], "신고": ["report", "laporan"], "차량": ["vehicle", "kendaraan"]}
LEX_BAN = {"월", "요약", "연", "년", "일", "건", "량", "율", "비", "수", "표", "적체과"}


def build_lexicon(chunks):
    """한글 요약 청크의 '한글(English)'·'English(한글)' 병기에서 한→영 용어집을 자동 추출하고 핵심 용어와 합침."""
    cnt = Counter()
    for c in chunks:
        if c["kind"] != "한글요약":
            continue
        for k, e in re.findall(r"([가-힣][가-힣 ·]{1,14})\(([A-Za-z][A-Za-z0-9 &/\-\.]{2,40})\)", c["text"]):
            cnt[(k.strip(), e.strip())] += 1
        for e, k in re.findall(r"([A-Za-z][A-Za-z0-9 &/\-]{2,40})\(([가-힣][가-힣 ·]{1,14})\)", c["text"]):
            cnt[(k.strip(), e.strip())] += 1
    lex = defaultdict(list)
    for (k, e), n in cnt.most_common():
        if n >= 2 and len(k) >= 2 and k not in LEX_BAN and not re.search(r"20\d\d|Summary", e) and len(lex[k]) < 3:
            lex[k].append(e)
    for k, v in CORE_TERMS.items():
        lex[k] = (lex.get(k, []) + v)[:5]
    return dict(lex)


def infer_months(q):
    return sorted({f"2026-{int(m):02d}" for m in MONTH_RE.findall(q) if 5 <= int(m) <= 12})


def infer_depts(q):
    return [d for d, p in DEPT_PAT if re.search(p, q)]


# ------------------------------------------------------------------ 청킹

def split_text(text, size=CHUNK_CHARS, overlap=OVERLAP_CHARS):
    """줄 단위로 모아 size 이하 청크를 만들고, 다음 청크는 직전 청크 끝 overlap 문자만큼 겹침."""
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    chunks, buf = [], ""
    for line in lines:
        while len(line) > size:  # 아주 긴 줄은 강제로 자름
            head, line = line[:size], line[size - overlap:]
            if buf:
                chunks.append(buf); buf = buf[-overlap:]
            chunks.append(head)
        if len(buf) + len(line) + 1 > size and buf:
            chunks.append(buf)
            buf = buf[-overlap:] + "\n" + line
        else:
            buf = (buf + "\n" + line) if buf else line
    if buf:
        chunks.append(buf)
    return [c for c in chunks if len(c.strip()) >= MIN_CHARS]


def page_of(loc):
    m = re.match(r"페이지 (\d+)", loc or "")
    return int(m.group(1)) if m else None


def make_chunks(con):
    out = []
    q = ("SELECT d.month, d.dept, COALESCE(d.kind,'원본'), d.file, c.loc, c.text FROM chunks c "
         "JOIN documents d ON d.id=c.doc_id ORDER BY d.month, d.dept, d.file, c.id")
    for month, dept, kind, file, loc, text in con.execute(q):
        for j, t in enumerate(split_text(text)):
            head = f"[{month} | {dept} | {kind} | {Path(file).stem} | {loc}]"
            out.append({"id": len(out), "month": month, "dept": dept, "kind": kind, "file": file,
                        "loc": loc, "page": page_of(loc), "part": j, "text": t,
                        "embed_text": head + "\n" + t,
                        "h": hashlib.sha1((head + t).encode("utf-8")).hexdigest()})
    return out


# ------------------------------------------------------------------ 임베딩 (e5: "query: " / "passage: " 접두어)

class Embedder:
    def __init__(self, name=MODEL):
        import torch
        from transformers import AutoModel, AutoTokenizer
        torch.set_num_threads(max(1, (torch.get_num_threads() or 4)))
        self.torch = torch
        self.tok = AutoTokenizer.from_pretrained(name)
        self.model = AutoModel.from_pretrained(name).eval()

    def encode(self, texts, prefix, batch=32, max_len=512, progress=False):
        vecs, t0 = [], time.time()
        for i in range(0, len(texts), batch):
            enc = self.tok([prefix + t for t in texts[i:i + batch]], padding=True, truncation=True,
                           max_length=max_len, return_tensors="pt")
            with self.torch.no_grad():
                h = self.model(**enc).last_hidden_state
            m = enc["attention_mask"].unsqueeze(-1).float()
            v = (h * m).sum(1) / m.sum(1)
            vecs.append(self.torch.nn.functional.normalize(v, dim=-1).numpy())
            if progress and (i // batch) % 20 == 0:
                print(f"  임베딩 {i + len(texts[i:i + batch])}/{len(texts)} ({time.time() - t0:.0f}s)", flush=True)
        return np.vstack(vecs).astype(np.float32) if vecs else np.zeros((0, 384), np.float32)


# ------------------------------------------------------------------ BM25 (한글은 글자 2-gram, 그 외는 단어)

TOKEN = re.compile(r"[가-힣]+|[a-z]+|\d+(?:[.,]\d+)*")


def tokenize(text):
    toks = []
    for w in TOKEN.findall(text.lower()):
        if "가" <= w[0] <= "힣":
            toks.extend(w[i:i + 2] for i in range(max(1, len(w) - 1)))
        else:
            toks.append(w)
    return toks


class BM25:
    def __init__(self, docs, k1=1.4, b=0.75):
        self.k1, self.b = k1, b
        self.tf = [Counter(tokenize(d)) for d in docs]
        self.len = np.array([sum(t.values()) for t in self.tf], dtype=np.float32)
        self.avg = float(self.len.mean()) if len(docs) else 1.0
        self.post = defaultdict(list)
        for i, t in enumerate(self.tf):
            for w, c in t.items():
                self.post[w].append((i, c))
        n = len(docs)
        self.idf = {w: math.log(1 + (n - len(p) + 0.5) / (len(p) + 0.5)) for w, p in self.post.items()}

    def scores(self, query):
        s = np.zeros(len(self.tf), dtype=np.float32)
        for w in set(tokenize(query)):
            idf = self.idf.get(w)
            if idf is None:
                continue
            for i, c in self.post[w]:
                s[i] += idf * c * (self.k1 + 1) / (c + self.k1 * (1 - self.b + self.b * self.len[i] / self.avg))
        return s


# ------------------------------------------------------------------ 색인

class Index:
    def __init__(self):
        meta = OUT / "meta.json"
        if not meta.exists():
            sys.exit("색인 없음: 먼저 `python rag.py build` 실행")
        self.meta = json.loads(meta.read_text(encoding="utf-8"))
        self.chunks = [json.loads(l) for l in (OUT / "chunks.jsonl").read_text(encoding="utf-8").splitlines()]
        self.emb = np.load(OUT / "emb.npy")
        self.bm25 = BM25([c["text"] for c in self.chunks])
        self.a_month = np.array([c["month"] for c in self.chunks])
        self.a_dept = np.array([c["dept"] for c in self.chunks])
        self.a_kind = np.array([c["kind"] for c in self.chunks])
        self.latest_month = max(c["month"] for c in self.chunks)
        self.lex = build_lexicon(self.chunks)
        self.n_alias = self._load_aliases()
        self._emb = None

    def _load_aliases(self):
        """data/mmr/aliases.json(한글 표기 ↔ 영문·인니어 이름 사전)을 용어집에 합침. MMR_RAG_NO_ALIAS=1이면 건너뜀(비교용)."""
        n, f = 0, PROJECT / "data" / "mmr" / "aliases.json"
        if f.exists() and not os.environ.get("MMR_RAG_NO_ALIAS"):
            for ko_list, en_list in json.loads(f.read_text(encoding="utf-8")).get("entries", []):
                for k in ko_list:
                    self.lex[k] = list(dict.fromkeys(self.lex.get(k, []) + en_list)); n += 1
        self._lex_ns = {re.sub(r"\s+", "", k): v for k, v in self.lex.items()}   # 띄어쓰기 무시 일치
        self._lex_keys = sorted(self._lex_ns, key=len, reverse=True)
        return n

    def expand(self, q):
        add, rest = [], re.sub(r"\s+", "", q)
        for k in self._lex_keys:
            if k in rest:
                add += self._lex_ns[k]
                rest = rest.replace(k, "|")
        return q + " " + " ".join(dict.fromkeys(add))

    def smart(self, query, k=8, kind="원본", qvec=None):
        """월·분과 추론 + 용어 확장 + 요약 경유 범위 좁히기 + 가중 RRF. 기본은 원본(쪽 근거) 청크만 반환."""
        exp = self.expand(query)
        qv = qvec if qvec is not None else self.embedder.encode([exp], "query: ")[0]
        base = self.a_kind == kind
        ms, ds = infer_months(query), infer_depts(query)
        if not ms and RECENT_RE.search(query):          # '최근·이번 달·현재' → 색인의 최신 월
            ms = [self.latest_month]
        m = base.copy()
        if ms:
            m &= np.isin(self.a_month, ms)
        d, b = self.emb @ qv, self.bm25.scores(exp)

        def ranked(s, mask, n=CAND):
            s = s.copy(); s[~mask] = -9
            o = np.argsort(-s)[:n]
            return o[s[o] > -9]
        lists, w = [ranked(d, m), ranked(b, m)], [1.0, BM25_W]
        if ds:
            md = m & np.isin(self.a_dept, ds)
            lists += [ranked(d, md), ranked(b, md)]; w += [1.0, 1.0]
        sm = self.a_kind == "한글요약"
        if ms:
            sm &= np.isin(self.a_month, ms)
        pairs = Counter((self.a_month[i], self.a_dept[i]) for i in ranked(d, sm, ROUTE_TOP)).most_common(ROUTE_PAIRS)
        pm = np.zeros(len(self.chunks), bool)
        for (mm, dp), _ in pairs:
            pm |= (self.a_month == mm) & (self.a_dept == dp)
        pm &= base
        lists += [ranked(d, pm), ranked(b, pm)]; w += [1.0, BM25_W]
        f = defaultdict(float)
        for li, order in enumerate(lists):
            for r, i in enumerate(order):
                f[int(i)] += w[li] / (RRF_K + r + 1)
        return [(i, f[i]) for i in sorted(f, key=lambda i: -f[i])[:k]]

    @property
    def embedder(self):
        if self._emb is None:
            self._emb = Embedder(self.meta["model"])
        return self._emb

    def mask(self, month=None, dept=None, kind=None):
        m = np.ones(len(self.chunks), bool)
        for key, val in (("month", month), ("dept", dept), ("kind", kind)):
            if val:
                m &= np.array([c[key] == val for c in self.chunks])
        return m

    def search(self, query, k=8, mode="smart", month=None, dept=None, kind=None, qvec=None):
        if mode == "smart":
            if month or dept:  # 사용자가 필터를 직접 지정하면 그 범위의 hybrid 사용
                mode = "hybrid"
            else:
                return self.smart(query, k, kind or "원본", qvec)
        allow = self.mask(month, dept, kind)
        rank = {}
        if mode in ("dense", "hybrid"):
            qv = qvec if qvec is not None else self.embedder.encode([query], "query: ")[0]
            d = self.emb @ qv
            d[~allow] = -9
            rank["dense"] = (np.argsort(-d)[:CAND], d)
        if mode in ("bm25", "hybrid"):
            b = self.bm25.scores(query)
            b[~allow] = -1
            order = np.argsort(-b)[:CAND]
            rank["bm25"] = (order[b[order] > 0], b)
        if mode == "hybrid":
            fused = defaultdict(float)
            for name, (order, _) in rank.items():
                for r, i in enumerate(order):
                    fused[int(i)] += 1.0 / (RRF_K + r + 1)
            top = sorted(fused, key=lambda i: -fused[i])[:k]
            return [(i, fused[i]) for i in top]
        order, s = rank[mode]
        return [(int(i), float(s[i])) for i in order[:k] if allow[i]]


def cmd_build(a):
    OUT.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(DB)
    chunks = make_chunks(con)
    cache = {}
    cf = OUT / "cache.npz"
    if cf.exists() and not a.rebuild:
        z = np.load(cf)
        cache = dict(zip(z["h"].tolist(), z["v"]))
    todo = [c for c in chunks if c["h"] not in cache]
    print(f"청크 {len(chunks):,}개 (신규 임베딩 {len(todo):,}개, 캐시 {len(chunks) - len(todo):,}개)")
    if todo:
        emb = Embedder()
        t0 = time.time()
        vecs = emb.encode([c["embed_text"] for c in todo], "passage: ", progress=True)
        print(f"임베딩 완료 {time.time() - t0:.0f}s")
        cache.update(zip([c["h"] for c in todo], vecs))
    mat = np.vstack([cache[c["h"]] for c in chunks]).astype(np.float32)
    np.save(OUT / "emb.npy", mat)
    keep = {c["h"] for c in chunks}
    hs = [h for h in cache if h in keep]
    np.savez(cf, h=np.array(hs), v=np.vstack([cache[h] for h in hs]))
    with open(OUT / "chunks.jsonl", "w", encoding="utf-8") as f:
        for c in chunks:
            f.write(json.dumps({k: v for k, v in c.items() if k != "embed_text"}, ensure_ascii=False) + "\n")
    meta = {"model": MODEL, "dim": int(mat.shape[1]), "chunks": len(chunks), "chunk_chars": CHUNK_CHARS,
            "overlap_chars": OVERLAP_CHARS, "built": time.strftime("%Y-%m-%d %H:%M"),
            "months": sorted({c["month"] for c in chunks}), "docs": len({(c["month"], c["file"]) for c in chunks})}
    (OUT / "meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"저장: {OUT} — {meta}")


def cmd_search(a):
    idx = Index()
    res = idx.search(a.query, a.k, a.mode, a.month, a.dept, a.kind)
    if a.mode == "smart":
        print(f"[질의 이해] 월 {infer_months(a.query) or '미지정'} | 분과 {infer_depts(a.query) or '미지정'} | "
              f"확장어 {idx.expand(a.query)[len(a.query):].strip()[:120] or '없음'}\n")
    for r, (i, s) in enumerate(res, 1):
        c = idx.chunks[i]
        snip = c["text"].replace("\n", " / ")[:a.chars]
        print(f"{r}. [{c['month']} | {c['dept']} | {c['kind']} | {c['file']} | {c['loc']}]  score {s:.4f}\n   {snip}\n")
    if not res:
        print("검색 결과 없음")
    if a.summary and a.mode == "smart" and not a.kind:
        print("--- 한글 요약본 근거 (쪽 번호는 요약문 안의 (p.N) 표기를 확인) ---")
        for r, (i, s) in enumerate(idx.search(a.query, a.summary, "smart", kind="한글요약"), 1):
            c = idx.chunks[i]
            print(f"S{r}. [{c['month']} | {c['dept']} | {c['file']} | {c['loc']}]  score {s:.4f}\n   {c['text'].replace(chr(10), ' / ')[:a.chars]}\n")


def cmd_stats(a):
    idx = Index()
    print(json.dumps(idx.meta, ensure_ascii=False, indent=1))
    t = Counter((c["month"], c["kind"]) for c in idx.chunks)
    for (m, k), n in sorted(t.items()):
        print(f"{m} {k}: {n:,}")


# ------------------------------------------------------------------ 평가

def relevant(c, gold):
    return any(c["file"] == g["file"] and c["page"] == g["page"] for g in gold)


def cmd_eval(a):
    idx = Index()
    qs = [json.loads(l) for l in Path(a.eval).read_text(encoding="utf-8").splitlines() if l.strip()]
    qv = idx.embedder.encode([q["q"] for q in qs], "query: ")
    qve = idx.embedder.encode([idx.expand(q["q"]) for q in qs], "query: ")   # smart: 용어 확장 질의
    configs = [("bm25", "bm25", None), ("dense", "dense", None), ("hybrid", "hybrid", None),
               ("hybrid·원본만", "hybrid", "원본"), ("smart", "smart", None)]
    K = a.k
    rows, per_q = [], defaultdict(dict)
    for name, mode, kind in configs:
        hit = {1: 0, 3: 0, 5: 0, K: 0}
        mrr = ndcg = rec = dm = 0.0
        t0 = time.time()
        for qi, q in enumerate(qs):
            res = idx.search(q["q"], K, mode, kind=kind, qvec=(qve[qi] if mode == "smart" else qv[qi]))
            rel = [relevant(idx.chunks[i], q["gold"]) for i, _ in res]
            first = next((r for r, x in enumerate(rel, 1) if x), None)
            for k in hit:
                hit[k] += bool(first and first <= k)
            mrr += 1 / first if first else 0
            dcg = sum(1 / math.log2(r + 1) for r, x in enumerate(rel, 1) if x)
            ideal = sum(1 / math.log2(r + 1) for r in range(1, min(len(q["gold"]), K) + 1))
            ndcg += dcg / ideal if ideal else 0
            found = {(idx.chunks[i]["file"], idx.chunks[i]["page"]) for i, _ in res}
            rec += sum((g["file"], g["page"]) in found for g in q["gold"]) / len(q["gold"])
            dm += any(idx.chunks[i]["month"] == q["month"] and idx.chunks[i]["dept"] == q["dept"] for i, _ in res[:5])
            per_q[q["id"]][name] = first
        n = len(qs)
        rows.append([name, *(hit[k] / n for k in (1, 3, 5, K)), mrr / n, ndcg / n, rec / n, dm / n,
                     (time.time() - t0) / n * 1000])
    head = ["방식", "Hit@1", "Hit@3", "Hit@5", f"Hit@{K}", f"MRR@{K}", f"nDCG@{K}", f"Recall@{K}", "월·분과 적중@5", "평균 ms/질문"]
    lines = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    for r in rows:
        lines.append("| " + r[0] + " | " + " | ".join(f"{x:.1%}" for x in r[1:9]) + f" | {r[9]:.0f} |")
    # 세부: 유형별·단서 유무별 (smart)
    def grp(key):
        g = defaultdict(list)
        for q in qs:
            g[q.get(key)].append(per_q[q["id"]]["smart"])
        return g
    sub = []
    for key, label in (("type", "유형"), ("has_hint", "월·분과 단서"), ("month", "월")):
        sub += [f"\n**smart — {label}별**\n", "| 구분 | 질문 수 | Hit@5 | MRR@10 |", "|---|---|---|---|"]
        for gk, firsts in sorted(grp(key).items(), key=lambda x: str(x[0])):
            h5 = sum(1 for f in firsts if f and f <= 5) / len(firsts)
            m = sum(1 / f for f in firsts if f) / len(firsts)
            sub.append(f"| {gk} | {len(firsts)} | {h5:.1%} | {m:.3f} |")
    miss = [q for q in qs if not per_q[q["id"]]["smart"] or per_q[q["id"]]["smart"] > 5]
    report = [f"# MMR RAG 검색 평가", "",
              f"- 기준일 {time.strftime('%Y-%m-%d')} | 질문 {len(qs)}개 | 색인 청크 {len(idx.chunks):,}개 | 모델 {idx.meta['model']}",
              f"- 정답 판정: 검색된 청크의 (원본 파일, 쪽)이 정답 위치와 같으면 적중. 한글요약 청크는 쪽 정보가 없어 엄격 기준에서는 적중으로 세지 않음.",
              f"- 월·분과 적중@5: 상위 5개 안에 질문의 월·분과 문서(원본·한글요약 무관)가 있는 비율", "", *lines, *sub, "",
              f"**smart 상위 5위 밖 질문 ({len(miss)}개)**", "", "| id | 유형 | 질문 | 순위 |", "|---|---|---|---|"]
    report += [f"| {q['id']} | {q['type']} | {q['q']} | {per_q[q['id']]['smart'] or '10위 밖'} |" for q in miss]
    text = "\n".join(report)
    print(text)
    if a.out:
        Path(a.out).write_text(text, encoding="utf-8")
        json.dump(per_q, open(Path(a.out).with_suffix(".json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("build"); p.add_argument("--rebuild", action="store_true")
    p = sub.add_parser("search"); p.add_argument("query"); p.add_argument("-k", type=int, default=8)
    p.add_argument("--month"); p.add_argument("--dept"); p.add_argument("--kind", choices=["원본", "한글요약"])
    p.add_argument("--mode", default="smart", choices=["smart", "hybrid", "dense", "bm25"]); p.add_argument("--chars", type=int, default=300)
    p.add_argument("--summary", type=int, default=2, help="smart 모드에서 함께 보여줄 한글 요약 청크 수(0이면 생략)")
    p = sub.add_parser("eval"); p.add_argument("eval"); p.add_argument("--out"); p.add_argument("-k", type=int, default=10)
    sub.add_parser("stats")
    a = ap.parse_args()
    {"build": cmd_build, "search": cmd_search, "eval": cmd_eval, "stats": cmd_stats}[a.cmd](a)


if __name__ == "__main__":
    main()
