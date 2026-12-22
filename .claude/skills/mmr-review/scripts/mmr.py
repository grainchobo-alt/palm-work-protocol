"""MMR(Monthly Management Report) 데이터베이스·검색·리스크 판정.

사용법 (DB 기본 위치: <프로젝트>/data/mmr/mmr.db, --db로 변경 가능)
  python mmr.py ingest <폴더|파일> --month 2026-08 [--kind 원본|한글요약] [--dept ...]
                                                         텍스트 추출·등록 (부서명 = 파일명을 depts.py로 표준화)
  python mmr.py normalize                                 기존 등록 문서의 부서명을 표준 분과명으로 일괄 변경
  python mmr.py docs [--month 2026-08]                    등록 파일 목록
  python mmr.py search "시운전 지연" [--from 2026-01] [--to 2026-08] [--dept ...] [--limit 10]
  python mmr.py summary-add --month 2026-08 --dept 전사 --file 요약.md
  python mmr.py summary-show --month 2026-07 [--dept ...]
  python mmr.py kpi-add --file kpi.json                   [{month, entity, metric, basis(월|누계), plan, actual, unit, higher_is_better}]
  python mmr.py kpi-show --month 2026-08
  python mmr.py issue-add --file issues.json              [{month, entity, issue_key, title, status(미해결|진행|해결), note}]
  python mmr.py risk --month 2026-08                      리스크 4개 기준 판정 (마크다운 표 출력)
"""
import argparse
import hashlib
import json
import re
import sqlite3
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

sys.path.insert(0, str(Path(__file__).resolve().parent))
from depts import canonical  # noqa: E402

PROJECT = Path(__file__).resolve().parents[4]
DEFAULT_DB = PROJECT / "data" / "mmr" / "mmr.db"

RATE_GAP = 0.10        # 기준 1·2: 달성률 ±10%p
TREND_MONTHS = 3       # 기준 3: 3개월 연속 악화
ISSUE_MONTHS = 2       # 기준 4: 2개월 이상 미해결

SCHEMA = """
CREATE TABLE IF NOT EXISTS documents(id INTEGER PRIMARY KEY, month TEXT, dept TEXT, file TEXT, fmt TEXT,
  sha1 TEXT UNIQUE, added TEXT DEFAULT CURRENT_TIMESTAMP);
CREATE TABLE IF NOT EXISTS chunks(id INTEGER PRIMARY KEY, doc_id INTEGER, month TEXT, dept TEXT, loc TEXT, text TEXT);
CREATE VIRTUAL TABLE IF NOT EXISTS chunks_fts USING fts5(text, content='chunks', content_rowid='id', tokenize='trigram');
CREATE TABLE IF NOT EXISTS summaries(month TEXT, dept TEXT, text TEXT, added TEXT DEFAULT CURRENT_TIMESTAMP,
  PRIMARY KEY(month, dept));
CREATE TABLE IF NOT EXISTS kpi(month TEXT, entity TEXT, metric TEXT, basis TEXT, plan REAL, actual REAL, unit TEXT,
  higher_is_better INTEGER DEFAULT 1, PRIMARY KEY(month, entity, metric, basis));
CREATE TABLE IF NOT EXISTS issues(month TEXT, entity TEXT, issue_key TEXT, title TEXT, status TEXT, note TEXT,
  PRIMARY KEY(month, entity, issue_key));
"""

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def connect(db):
    Path(db).parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(db)
    con.executescript(SCHEMA)
    if "kind" not in [r[1] for r in con.execute("PRAGMA table_info(documents)")]:  # v2: 원본/한글요약 구분
        con.execute("ALTER TABLE documents ADD COLUMN kind TEXT DEFAULT '원본'")
    return con


# ---------------------------------------------------------------- 텍스트 추출 (청크 = (위치, 텍스트))

def pack(paras, size=800, prefix="문단"):
    out, buf, start = [], [], 1
    for i, p in enumerate(paras, 1):
        buf.append(p)
        if sum(len(x) for x in buf) >= size:
            out.append((f"{prefix} {start}-{i}", "\n".join(buf)))
            buf, start = [], i + 1
    if buf:
        out.append((f"{prefix} {start}-{len(paras)}", "\n".join(buf)))
    return out


def ex_docx(path):
    root = ET.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    paras = ["".join(t.text or "" for t in p.iter(W + "t")) for p in root.iter(W + "p")]
    return pack([p for p in paras if p.strip()])


def ex_pptx(path):
    z = zipfile.ZipFile(path)
    names = sorted((n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)),
                   key=lambda n: int(re.findall(r"\d+", n)[0]))
    out = []
    for n in names:
        root = ET.fromstring(z.read(n))
        paras = ["".join(t.text or "" for t in p.iter(A + "t")) for p in root.iter(A + "p")]
        text = "\n".join(p for p in paras if p.strip())
        if text:
            out.append((f"슬라이드 {re.findall(r'\d+', n)[0]}", text))
    return out


def ex_xlsx(path, block=50):
    z = zipfile.ZipFile(path)
    ss = []
    if "xl/sharedStrings.xml" in z.namelist():
        ss = ["".join(t.text or "" for t in si.iter(S + "t"))
              for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter(S + "si")]
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rid = {r.get("Id"): r.get("Target") for r in rels}
    RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    out = []
    for sh in wb.iter(S + "sheet"):
        target = rid.get(sh.get(RNS), "")
        target = target.lstrip("/")
        target = target if target.startswith("xl/") else "xl/" + target
        if target not in z.namelist():
            continue
        rows = []
        for r in ET.fromstring(z.read(target)).iter(S + "row"):
            vals = []
            for c in r.iter(S + "c"):
                v = c.find(S + "v")
                if v is None:
                    isv = c.find(S + "is")
                    if isv is not None:
                        vals.append("".join(t.text or "" for t in isv.iter(S + "t")))
                    continue
                val = v.text or ""
                vals.append(ss[int(val)] if c.get("t") == "s" else val)
            if any(x.strip() for x in vals):
                rows.append(" | ".join(vals))
        for i in range(0, len(rows), block):
            out.append((f"시트 {sh.get('name')} 행 {i + 1}-{min(i + block, len(rows))}", "\n".join(rows[i:i + block])))
    return out


def ex_pdf(path):
    try:
        from pypdf import PdfReader
    except ImportError:
        raise RuntimeError("PDF 추출에는 pypdf 설치 필요 (pip install pypdf)")
    return [(f"페이지 {i + 1}", p.extract_text() or "") for i, p in enumerate(PdfReader(str(path)).pages)]


def ex_text(path):
    return pack([line for line in Path(path).read_text(encoding="utf-8", errors="ignore").splitlines() if line.strip()])


EXTRACT = {".docx": ex_docx, ".pptx": ex_pptx, ".xlsx": ex_xlsx, ".xlsm": ex_xlsx, ".pdf": ex_pdf,
           ".txt": ex_text, ".md": ex_text, ".csv": ex_text}


# ---------------------------------------------------------------- 명령

def cmd_ingest(con, a):
    src = Path(a.folder)
    files = [src] if src.is_file() else [p for p in sorted(src.rglob("*")) if p.suffix.lower() in EXTRACT]
    added = skipped = failed = 0
    for p in files:
        sha = hashlib.sha1(p.read_bytes()).hexdigest()
        if con.execute("SELECT 1 FROM documents WHERE sha1=?", (sha,)).fetchone():
            skipped += 1
            continue
        try:
            chunks = EXTRACT[p.suffix.lower()](p)
        except Exception as e:
            print(f"추출 실패: {p.name} — {e}")
            failed += 1
            continue
        dept = a.dept or canonical(p.stem)
        cur = con.execute("INSERT INTO documents(month,dept,file,fmt,sha1,kind) VALUES(?,?,?,?,?,?)",
                          (a.month, dept, p.name, p.suffix.lower(), sha, a.kind))
        for loc, text in chunks:
            if text.strip():
                c = con.execute("INSERT INTO chunks(doc_id,month,dept,loc,text) VALUES(?,?,?,?,?)",
                                (cur.lastrowid, a.month, dept, loc, text))
                con.execute("INSERT INTO chunks_fts(rowid,text) VALUES(?,?)", (c.lastrowid, text))
        added += 1
        print(f"등록: {p.name} → {dept} / {a.kind} ({len(chunks)}청크)")
    con.commit()
    print(f"완료: 등록 {added}, 중복 생략 {skipped}, 실패 {failed}")


def cmd_normalize(con, a):
    n = 0
    for did, dept, file in con.execute("SELECT id,dept,file FROM documents").fetchall():
        new = canonical(Path(file).stem)
        if new != dept:
            con.execute("UPDATE documents SET dept=? WHERE id=?", (new, did))
            con.execute("UPDATE chunks SET dept=? WHERE doc_id=?", (new, did))
            n += 1
    con.commit()
    print(f"부서명 표준화: {n}건 변경")


def cmd_docs(con, a):
    q = "SELECT month,dept,kind,file,fmt,(SELECT COUNT(*) FROM chunks WHERE doc_id=d.id) FROM documents d"
    rows = con.execute(q + (" WHERE month=?" if a.month else "") + " ORDER BY month,dept",
                       (a.month,) if a.month else ()).fetchall()
    for r in rows:
        print(" | ".join(map(str, r)))
    print(f"총 {len(rows)}건")


def cmd_search(con, a):
    cond, args = [], []
    if a.date_from:
        cond.append("c.month>=?"); args.append(a.date_from)
    if a.date_to:
        cond.append("c.month<=?"); args.append(a.date_to)
    if a.dept:
        cond.append("c.dept LIKE ?"); args.append(f"%{a.dept}%")
    terms = a.query.split()
    if all(len(t) >= 3 for t in terms):
        fts = " AND ".join('"' + t.replace('"', '""') + '"' for t in terms)
        sql = ("SELECT c.month,c.dept,d.file,c.loc,c.text FROM chunks_fts f JOIN chunks c ON c.id=f.rowid "
               "JOIN documents d ON d.id=c.doc_id WHERE chunks_fts MATCH ?" + "".join(" AND " + x for x in cond)
               + " ORDER BY c.month DESC, rank LIMIT ?")
        args = [fts] + args
    else:  # 3글자 미만 검색어는 trigram 색인 대신 부분 일치
        like = " AND ".join("c.text LIKE ?" for _ in terms)
        sql = ("SELECT c.month,c.dept,d.file,c.loc,c.text FROM chunks c JOIN documents d ON d.id=c.doc_id WHERE "
               + like + "".join(" AND " + x for x in cond) + " ORDER BY c.month DESC LIMIT ?")
        args = [f"%{t}%" for t in terms] + args
    rows = con.execute(sql, args + [a.limit]).fetchall()
    for month, dept, file, loc, text in rows:
        i = min((text.find(t) for t in terms if t in text), default=0)
        snippet = text[max(0, i - 120): i + 240].replace("\n", " / ")
        print(f"[{month} | {dept} | {file} | {loc}]\n  …{snippet}…\n")
    print(f"검색 결과 {len(rows)}건")


def cmd_summary_add(con, a):
    con.execute("INSERT OR REPLACE INTO summaries(month,dept,text) VALUES(?,?,?)",
                (a.month, a.dept, Path(a.file).read_text(encoding="utf-8")))
    con.commit()
    print(f"요약 저장: {a.month} / {a.dept}")


def cmd_summary_show(con, a):
    q = "SELECT month,dept,text FROM summaries WHERE month=?" + (" AND dept=?" if a.dept else "")
    for month, dept, text in con.execute(q, (a.month, a.dept) if a.dept else (a.month,)):
        print(f"===== {month} / {dept}\n{text}\n")


def cmd_kpi_add(con, a):
    rows = json.loads(Path(a.file).read_text(encoding="utf-8"))
    for r in rows:
        if r["basis"] not in ("월", "누계"):
            raise SystemExit(f"basis는 '월' 또는 '누계': {r}")
        con.execute("INSERT OR REPLACE INTO kpi VALUES(?,?,?,?,?,?,?,?)",
                    (r["month"], r["entity"], r["metric"], r["basis"], r.get("plan"), r.get("actual"),
                     r.get("unit", ""), int(r.get("higher_is_better", 1))))
    con.commit()
    print(f"KPI {len(rows)}건 저장")


def cmd_kpi_show(con, a):
    for r in con.execute("SELECT * FROM kpi WHERE month=? ORDER BY entity,metric,basis", (a.month,)):
        print(" | ".join("" if x is None else str(x) for x in r))


def cmd_issue_add(con, a):
    rows = json.loads(Path(a.file).read_text(encoding="utf-8"))
    for r in rows:
        con.execute("INSERT OR REPLACE INTO issues VALUES(?,?,?,?,?,?)",
                    (r["month"], r["entity"], r["issue_key"], r.get("title", ""), r.get("status", "미해결"), r.get("note", "")))
    con.commit()
    print(f"이슈 {len(rows)}건 저장")


def prev_months(month, k):
    y, m = map(int, month.split("-"))
    out = []
    for _ in range(k):
        m -= 1
        if m == 0:
            y, m = y - 1, 12
        out.append(f"{y:04d}-{m:02d}")
    return out


def cmd_risk(con, a):
    out = ["| 기준 | 법인 | 지표 | 판정 | 근거 |", "|---|---|---|---|---|"]
    rows = con.execute("SELECT entity,metric,basis,plan,actual,unit,higher_is_better FROM kpi WHERE month=?",
                       (a.month,)).fetchall()
    if not rows:
        out.append(f"| 1·2·3 | — | — | 비교 불가(데이터 부족) | {a.month} KPI 미등록 |")
    for basis, label in (("월", "1. 당월 계획 대비"), ("누계", "2. 연 누계 계획 대비")):
        for ent, met, b, plan, act, unit, hib in rows:
            if b != basis:
                continue
            if not plan or act is None:
                out.append(f"| {label} | {ent} | {met} | 비교 불가(데이터 부족) | 계획 또는 실적 없음 |")
                continue
            rate = act / plan
            if abs(rate - 1) >= RATE_GAP:
                over = rate > 1
                good = over == bool(hib)
                out.append(f"| {label} | {ent} | {met} | 계획 {'상회' if over else '하회'}({'긍정' if good else '주의'}) "
                           f"| 달성률 {rate:.1%} (계획 {plan:,.1f} / 실적 {act:,.1f} {unit}) |")
    months = [a.month] + prev_months(a.month, TREND_MONTHS)  # 3개월 연속 악화 = 전월 대비 악화 3회
    for ent, met, b, _, _, unit, hib in rows:
        if b != "월":
            continue
        vals = []
        for m in months:
            r = con.execute("SELECT actual FROM kpi WHERE month=? AND entity=? AND metric=? AND basis='월'",
                            (m, ent, met)).fetchone()
            vals.append(r[0] if r else None)
        if None in vals:
            continue  # 추세 비교 대상 월 부족 시 생략 (하단 요약에 표기)
        seq = list(reversed(vals))  # 과거 → 당월
        worse = all((seq[i + 1] < seq[i]) if hib else (seq[i + 1] > seq[i]) for i in range(TREND_MONTHS))
        if worse:
            out.append(f"| 3. {TREND_MONTHS}개월 연속 악화 | {ent} | {met} | 주의 | "
                       + " → ".join(f"{v:,.1f}" for v in seq) + f" {unit} |")
    keys = con.execute("SELECT entity,issue_key,title FROM issues WHERE month=? AND status<>'해결'", (a.month,)).fetchall()
    for ent, key, title in keys:
        n = 1
        for m in prev_months(a.month, 24):
            r = con.execute("SELECT status FROM issues WHERE month=? AND entity=? AND issue_key=?", (m, ent, key)).fetchone()
            if not r or r[0] == "해결":
                break
            n += 1
        if n >= ISSUE_MONTHS:
            out.append(f"| 4. 이슈 {ISSUE_MONTHS}개월 이상 미해결 | {ent} | {title or key} | 주의 | {n}개월째 미해결 |")
    if len(out) == 2:
        out.append("| — | — | — | 해당 없음 | 4개 기준 모두 감지 항목 없음 |")
    have = con.execute("SELECT COUNT(DISTINCT month) FROM kpi WHERE month IN (%s)" % ",".join("?" * len(months)),
                       months).fetchone()[0]
    print("\n".join(out))
    if have < len(months):
        print(f"\n※ 기준 3: 비교 대상 {len(months)}개월 중 {have}개월만 등록되어 일부 지표는 비교 불가(데이터 부족).")


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", default=str(DEFAULT_DB))
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("ingest"); p.add_argument("folder"); p.add_argument("--month", required=True); p.add_argument("--dept")
    p.add_argument("--kind", default="원본", choices=["원본", "한글요약"])
    sub.add_parser("normalize")
    p = sub.add_parser("docs"); p.add_argument("--month")
    p = sub.add_parser("search"); p.add_argument("query"); p.add_argument("--from", dest="date_from")
    p.add_argument("--to", dest="date_to"); p.add_argument("--dept"); p.add_argument("--limit", type=int, default=10)
    p = sub.add_parser("summary-add"); p.add_argument("--month", required=True); p.add_argument("--dept", required=True)
    p.add_argument("--file", required=True)
    p = sub.add_parser("summary-show"); p.add_argument("--month", required=True); p.add_argument("--dept")
    p = sub.add_parser("kpi-add"); p.add_argument("--file", required=True)
    p = sub.add_parser("kpi-show"); p.add_argument("--month", required=True)
    p = sub.add_parser("issue-add"); p.add_argument("--file", required=True)
    p = sub.add_parser("risk"); p.add_argument("--month", required=True)
    a = ap.parse_args()
    if a.cmd != "ingest" and a.cmd and not re.match(r"^\d{4}-\d{2}$", getattr(a, "month", None) or "2000-01"):
        sys.exit("month 형식은 YYYY-MM")
    con = connect(a.db)
    {"ingest": cmd_ingest, "normalize": cmd_normalize, "docs": cmd_docs, "search": cmd_search, "summary-add": cmd_summary_add,
     "summary-show": cmd_summary_show, "kpi-add": cmd_kpi_add, "kpi-show": cmd_kpi_show,
     "issue-add": cmd_issue_add, "risk": cmd_risk}[a.cmd](con, a)


if __name__ == "__main__":
    main()
