"""MMR 분과별 누적 관리 — 월별 KPI 추이 · 이슈 이력 · 변경 로그 · 리스크 추이.

mmr.db(kpi·issues)에 변경 로그(changes)와 분과 이력(history)을 더해, 분과 × 월 × 지표로 입체 조회함.

사용법
  python mmr_track.py load <폴더> [--replace-month 2026-09]
      폴더 안 kpi_*.json · issues_*.json · changes.json · history.md 등록 (하위 폴더 포함)
      kpi_<YYYY-MM>_aligned.json 이 있으면 그 달·그 분과 KPI를 교체함
  python mmr_track.py change-add --file changes.json      변경 로그 추가
  python mmr_track.py report --to 2026-09 [--from 2026-05] [--out-dir outputs/mmr/track]
      → MMR_누적관리_<기간>.xlsx (Index, 분과요약, KPI추이, 이슈이력, 변경로그, 리스크추이)
      → MMR_누적관리_<기간>.html (분과별 대시보드, 오프라인 단일 파일)
  python mmr_track.py dept "<분과>" [--to 2026-09]          분과 한 곳의 추이·이슈·변경을 터미널 출력
"""
import argparse
import contextlib
import io
import json
import re
import sqlite3
import sys
from collections import defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import mmr  # noqa: E402
from depts import DEPTS, canonical, order  # noqa: E402

SCHEMA = """
CREATE TABLE IF NOT EXISTS changes(month TEXT, dept TEXT, type TEXT, title TEXT, detail TEXT, metric TEXT,
  issue_key TEXT, source TEXT, PRIMARY KEY(month, dept, title));
CREATE TABLE IF NOT EXISTS history(dept TEXT, upto TEXT, text TEXT, PRIMARY KEY(dept, upto));
"""
TYPES = ["신규", "악화", "개선", "해결", "지속", "계획변경", "조직·체계"]


def connect(db):
    con = mmr.connect(db)
    con.executescript(SCHEMA)
    return con


def dept_of(entity):
    m = re.match(r"\[([^\]]+)\]", entity or "")
    return canonical(m.group(1)) if m else "기타"


def months_between(a, b):
    y, m = map(int, a.split("-"))
    out = []
    while f"{y:04d}-{m:02d}" <= b:
        out.append(f"{y:04d}-{m:02d}")
        m += 1
        if m == 13:
            y, m = y + 1, 1
    return out


# ------------------------------------------------------------------ 적재

def load_json(p):
    return json.loads(Path(p).read_text(encoding="utf-8"))


def cmd_load(con, a):
    root = Path(a.folder)
    n = defaultdict(int)
    for f in sorted(root.rglob("*_aligned.json")):           # 9월 등 기준월 KPI 교체
        rows = load_json(f)
        if not rows:
            continue
        month = rows[0]["month"]
        for d in {dept_of(r["entity"]) for r in rows}:
            con.execute("DELETE FROM kpi WHERE month=? AND entity LIKE ?", (month, f"[{d}]%"))
        _kpi(con, rows); n["kpi(교체)"] += len(rows)
    for f in sorted(root.rglob("kpi_*.json")):
        if f.name.endswith("_aligned.json"):
            continue
        rows = load_json(f); _kpi(con, rows); n["kpi"] += len(rows)
    for f in sorted(root.rglob("issues_*.json")):
        rows = load_json(f); _issues(con, rows); n["issues"] += len(rows)
    for f in sorted(root.rglob("changes.json")):
        rows = load_json(f); _changes(con, rows); n["changes"] += len(rows)
    for f in sorted(list(root.rglob("history.md"))):
        text = f.read_text(encoding="utf-8")
        m = re.search(r"##\s*(.+?)\s+\d+~\d+월", text)
        dept = canonical(m.group(1).strip()) if m else canonical(f.parent.name.replace("_", " "))
        con.execute("INSERT OR REPLACE INTO history VALUES(?,?,?)", (dept, a.upto, text)); n["history"] += 1
    con.commit()
    print("적재:", dict(n))


def _kpi(con, rows):
    for r in rows:
        if r.get("basis") not in ("월", "누계") or r.get("actual") is None:
            continue
        con.execute("INSERT OR REPLACE INTO kpi VALUES(?,?,?,?,?,?,?,?)",
                    (r["month"], r["entity"], r["metric"], r["basis"], r.get("plan"), r["actual"],
                     r.get("unit", ""), int(r.get("higher_is_better", 1))))


def _issues(con, rows):
    for r in rows:
        con.execute("INSERT OR REPLACE INTO issues VALUES(?,?,?,?,?,?)",
                    (r["month"], r["entity"], r["issue_key"], r.get("title", ""), r.get("status", "미해결"), r.get("note", "")))


def _changes(con, rows):
    for r in rows:
        con.execute("INSERT OR REPLACE INTO changes VALUES(?,?,?,?,?,?,?,?)",
                    (r["month"], canonical(r.get("dept", "")), r.get("type", ""), r.get("title", ""), r.get("detail", ""),
                     r.get("metric"), r.get("issue_key"), r.get("source", "")))


def cmd_change_add(con, a):
    rows = load_json(a.file); _changes(con, rows); con.commit()
    print(f"변경 로그 {len(rows)}건 저장")


# ------------------------------------------------------------------ 집계

def risk_rows(con, month):
    """mmr.py risk 결과를 (기준, entity, 지표, 판정) 목록으로."""
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        mmr.cmd_risk(con, argparse.Namespace(month=month))
    out = []
    for line in buf.getvalue().splitlines():
        c = [x.strip() for x in line.strip().strip("|").split("|")]
        if len(c) >= 5 and c[0][:1].isdigit():
            out.append({"crit": c[0][0], "entity": c[1], "metric": c[2], "judge": c[3], "basis": c[4]})
    return out


def collect(con, frm, to):
    months = months_between(frm, to)
    ph = ",".join("?" * len(months))
    kpi = defaultdict(dict)   # (dept, entity, metric, basis, unit, hib) -> month -> (plan, actual)
    for m, ent, met, b, plan, act, unit, hib in con.execute(f"SELECT * FROM kpi WHERE month IN ({ph})", months):
        kpi[(dept_of(ent), ent, met, b, unit or "", hib)][m] = (plan, act)
    issues = defaultdict(dict)  # (dept, entity, key) -> month -> (status, title, note)
    for m, ent, key, title, st, note in con.execute(f"SELECT * FROM issues WHERE month IN ({ph})", months):
        issues[(dept_of(ent), ent, key)][m] = (st, title, note)
    changes = [dict(zip(["month", "dept", "type", "title", "detail", "metric", "issue_key", "source"], r))
               for r in con.execute(f"SELECT * FROM changes WHERE month IN ({ph}) ORDER BY month", months)]
    risks = {m: risk_rows(con, m) for m in months}
    hist = dict(con.execute("SELECT dept, text FROM history ORDER BY upto"))
    return months, kpi, issues, changes, risks, hist


def trend_label(vals, hib):
    xs = [v for v in vals if v is not None]
    if len(xs) < 2:
        return "—"
    d = xs[-1] - xs[0]
    if abs(d) <= abs(xs[0]) * 0.02:
        return "보합"
    return "개선" if (d > 0) == bool(hib) else "악화"


def issue_age(hist, months):
    """마지막 달 기준 연속 미해결 개월 수와 첫 등장 월."""
    first = next((m for m in months if m in hist), None)
    n = 0
    for m in reversed(months):
        if m not in hist or hist[m][0] == "해결":
            break
        n += 1
    return first, n


# ------------------------------------------------------------------ 엑셀

def write_xlsx(path, months, kpi, issues, changes, risks):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    HEAD = PatternFill("solid", fgColor="D9E1F2"); BOLD = Font(bold=True)
    RED = PatternFill("solid", fgColor="F8CBAD"); GRN = PatternFill("solid", fgColor="E2EFDA"); YEL = PatternFill("solid", fgColor="FFF2CC")
    wb = Workbook()

    def sheet(name, heads, rows, widths=None):
        ws = wb.create_sheet(name)
        ws.append(heads)
        for c in ws[1]:
            c.fill, c.font = HEAD, BOLD
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for r in rows:
            ws.append(r)
        ws.freeze_panes = "B2"
        for i, w in enumerate(widths or [], 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.auto_filter.ref = ws.dimensions
        return ws

    idx = wb.active; idx.title = "Index"
    info = [("MMR 분과별 누적 관리", ""), ("기간", f"{months[0]} ~ {months[-1]}"), ("원천", "data/mmr/mmr.db (kpi, issues, changes)"),
            ("", ""), ("시트", "내용"), ("분과요약", "분과 × 월: KPI 수, 리스크 주의 수, 미해결 이슈 수, 변경 건수"),
            ("KPI추이", "분과·지표별 월 실적·계획·달성률, 추세(첫 달 대비 마지막 달)"),
            ("이슈이력", "이슈 키별 월 상태, 첫 등장, 연속 미해결 개월"), ("변경로그", "월별 변경 사항(신규·악화·개선·해결·지속·계획변경)"),
            ("리스크추이", "월별 mmr.py risk 판정 중 '주의' 항목"), ("", ""),
            ("주", "달성률 = 실적 ÷ 계획(계산값). 원가 등 낮을수록 좋은 지표는 '낮을수록 좋음' 열 표기. 지표명이 월마다 다르면 별도 행으로 집계됨")]
    for r in info:
        idx.append(r)
    idx["A1"].font = Font(bold=True, size=14); idx.column_dimensions["A"].width = 16; idx.column_dimensions["B"].width = 90
    for c in idx[5]:
        c.fill, c.font = HEAD, BOLD

    depts = sorted({k[0] for k in kpi} | {k[0] for k in issues} | {c["dept"] for c in changes}, key=order)
    rows = []
    for d in depts:
        for m in months:
            nk = sum(1 for k, v in kpi.items() if k[0] == d and m in v)
            nr = sum(1 for r in risks[m] if dept_of(r["entity"]) == d and "주의" in r["judge"])
            ni = sum(1 for k, v in issues.items() if k[0] == d and m in v and v[m][0] != "해결")
            nc = sum(1 for c in changes if c["dept"] == d and c["month"] == m)
            rows.append([d, m, nk, nr, ni, nc])
    sheet("분과요약", ["분과", "월", "KPI 수", "리스크 주의", "미해결 이슈", "변경 건수"], rows, [20, 10, 10, 12, 12, 12])

    heads = ["분과", "법인·단위", "지표", "기준", "단위", "낮을수록 좋음"]
    for m in months:
        heads += [f"{m} 실적", f"{m} 계획", f"{m} 달성률"]
    heads += ["추세", "등록 개월"]
    rows = []
    for (d, ent, met, b, unit, hib), mv in sorted(kpi.items(), key=lambda x: (order(x[0][0]), x[0][1], x[0][2], x[0][3])):
        r = [d, ent, met, b, unit, "" if hib else "예"]
        for m in months:
            p, act = mv.get(m, (None, None))
            r += [act, p, (act / p) if (p and act is not None) else None]
        r += [trend_label([mv.get(m, (None, None))[1] for m in months], hib), len(mv)]
        rows.append(r)
    ws = sheet("KPI추이", heads, rows, [18, 28, 36, 6, 10, 8] + [11, 11, 9] * len(months) + [8, 8])
    for row in ws.iter_rows(min_row=2):
        for j in range(len(months)):
            c = row[6 + j * 3 + 2]
            c.number_format = "0.0%"
            hib = row[5].value != "예"
            if c.value is not None and abs(c.value - 1) >= mmr.RATE_GAP:
                c.fill = GRN if (c.value > 1) == hib else RED
        t = row[6 + len(months) * 3]
        t.fill = RED if t.value == "악화" else GRN if t.value == "개선" else PatternFill()

    heads = ["분과", "법인·단위", "이슈 키", "이슈명(최근)"] + months + ["첫 등장", "연속 미해결(개월)", "최근 비고"]
    rows = []
    for (d, ent, key), mv in sorted(issues.items(), key=lambda x: (order(x[0][0]), x[0][1], x[0][2])):
        last = mv[max(mv)]
        first, age = issue_age(mv, months)
        rows.append([d, ent, key, last[1]] + [mv.get(m, ("",))[0] for m in months] + [first, age, last[2]])
    ws = sheet("이슈이력", heads, rows, [18, 26, 30, 40] + [9] * len(months) + [10, 12, 50])
    for row in ws.iter_rows(min_row=2):
        for j in range(len(months)):
            c = row[4 + j]
            c.fill = RED if c.value == "미해결" else YEL if c.value == "진행" else GRN if c.value == "해결" else PatternFill()
        if (row[5 + len(months)].value or 0) >= mmr.ISSUE_MONTHS:
            row[5 + len(months)].fill = RED

    sheet("변경로그", ["월", "분과", "유형", "제목", "내용", "관련 지표", "관련 이슈", "출처"],
          [[c["month"], c["dept"], c["type"], c["title"], c["detail"], c["metric"], c["issue_key"], c["source"]]
           for c in sorted(changes, key=lambda c: (c["month"], order(c["dept"])))], [9, 18, 9, 40, 70, 24, 22, 30])
    sheet("리스크추이", ["월", "기준", "분과", "법인·단위", "지표", "판정", "근거"],
          [[m, r["crit"], dept_of(r["entity"]), r["entity"], r["metric"], r["judge"], r["basis"]]
           for m in months for r in risks[m] if "주의" in r["judge"]], [9, 6, 18, 28, 34, 16, 50])
    wb.save(path)


# ------------------------------------------------------------------ HTML 대시보드 (오프라인 단일 파일)

def write_html(path, months, kpi, issues, changes, risks, hist):
    data = {"months": months, "depts": [], "kpi": [], "issues": [], "changes": changes, "risk": [], "hist": hist}
    depts = sorted({k[0] for k in kpi} | {k[0] for k in issues} | {c["dept"] for c in changes}, key=order)
    data["depts"] = depts
    for (d, ent, met, b, unit, hib), mv in kpi.items():
        data["kpi"].append({"d": d, "e": ent, "m": met, "b": b, "u": unit, "hib": hib,
                            "v": [mv.get(m, (None, None))[1] for m in months],
                            "p": [mv.get(m, (None, None))[0] for m in months], "n": len(mv)})
    for (d, ent, key), mv in issues.items():
        first, age = issue_age(mv, months)
        last = mv[max(mv)]
        data["issues"].append({"d": d, "e": ent, "k": key, "t": last[1], "note": last[2], "s": [mv.get(m, ("",))[0] for m in months],
                               "first": first, "age": age})
    for m in months:
        for r in risks[m]:
            if "주의" in r["judge"]:
                data["risk"].append({"month": m, "d": dept_of(r["entity"]), "c": r["crit"], "e": r["entity"], "m": r["metric"], "b": r["basis"]})
    html = TEMPLATE.replace("/*DATA*/null", json.dumps(data, ensure_ascii=False)).replace("{{PERIOD}}", f"{months[0]} ~ {months[-1]}")
    Path(path).write_text(html, encoding="utf-8")


TEMPLATE = r"""<!doctype html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>MMR 누적 관리</title>
<style>
:root{--bg:#f6f7f9;--card:#fff;--ink:#1d2433;--sub:#5b6577;--line:#dde2ea;--acc:#1f3a5f;--red:#c0392b;--redbg:#fbe3e0;--grn:#1e7d4f;--grnbg:#e2f2e9;--yel:#9a6b00;--yelbg:#fff4d6}
@media (prefers-color-scheme:dark){:root{--bg:#12161d;--card:#1a2029;--ink:#e6e9ef;--sub:#9aa4b5;--line:#2a323e;--acc:#8fb4e3;--red:#ff8a7a;--redbg:#3a2220;--grn:#7fd3a5;--grnbg:#1d3328;--yel:#f3c969;--yelbg:#3a321c}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.5 "Malgun Gothic","Apple SD Gothic Neo",sans-serif}
header{padding:18px 24px;border-bottom:1px solid var(--line);background:var(--card)}h1{margin:0;font-size:20px;color:var(--acc)}header p{margin:4px 0 0;color:var(--sub)}
.wrap{display:grid;grid-template-columns:220px 1fr;min-height:calc(100vh - 70px)}nav{border-right:1px solid var(--line);padding:12px;background:var(--card)}
nav button{display:flex;justify-content:space-between;width:100%;text-align:left;border:0;background:none;color:var(--ink);padding:8px 10px;border-radius:6px;cursor:pointer;font:inherit}
nav button.on{background:var(--acc);color:#fff}nav .b{font-size:12px;background:var(--redbg);color:var(--red);border-radius:9px;padding:0 7px}
main{padding:18px 24px;overflow:auto}.tabs{display:flex;gap:6px;margin-bottom:14px;flex-wrap:wrap}.tabs button{border:1px solid var(--line);background:var(--card);color:var(--ink);padding:6px 12px;border-radius:16px;cursor:pointer;font:inherit}
.tabs button.on{border-color:var(--acc);color:var(--acc);font-weight:700}.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin-bottom:16px}
.card{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:10px 12px}.card .k{color:var(--sub);font-size:12px}.card .v{font-size:22px;font-weight:700}
table{border-collapse:collapse;width:100%;background:var(--card);font-size:13px}th,td{border:1px solid var(--line);padding:5px 7px;vertical-align:top}th{background:var(--bg);position:sticky;top:0}
td.n{text-align:right;white-space:nowrap}.bad{background:var(--redbg);color:var(--red)}.good{background:var(--grnbg);color:var(--grn)}.mid{background:var(--yelbg);color:var(--yel)}
.muted{color:var(--sub)}input[type=search]{padding:6px 10px;border:1px solid var(--line);border-radius:6px;background:var(--card);color:var(--ink);width:260px;margin-bottom:10px}
.hist{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:12px 16px;white-space:pre-wrap}svg.sp{vertical-align:middle}
@media (max-width:760px){.wrap{grid-template-columns:1fr}nav{display:flex;overflow:auto;border-right:0;border-bottom:1px solid var(--line)}nav button{white-space:nowrap;width:auto}main{padding:12px 16px}}
</style></head><body>
<header><h1>PT PAR MMR 분과별 누적 관리</h1><p>{{PERIOD}} · 원천: mmr.db (원본 MMR · 한글 요약본 기반 추출) · 사내 한정</p></header>
<div class="wrap"><nav id="nav"></nav><main><div class="tabs" id="tabs"></div><div id="view"></div></main></div>
<script>
const D=/*DATA*/null;let dept="전체",tab="개요";const M=D.months,fm=v=>v==null?"":(Math.abs(v)>=1000?v.toLocaleString("ko-KR",{maximumFractionDigits:0}):(+v).toLocaleString("ko-KR",{maximumFractionDigits:2}));
const esc=s=>(s??"").toString().replace(/[&<>]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;"}[c]));
const inD=x=>dept==="전체"||x.d===dept||x.dept===dept;
function spark(v,hib){const xs=v.map((y,i)=>[i,y]).filter(p=>p[1]!=null);if(xs.length<2)return"";const ys=xs.map(p=>p[1]),lo=Math.min(...ys),hi=Math.max(...ys),r=hi-lo||1;
const pts=xs.map(([i,y])=>`${4+i*(72/(M.length-1))},${22-((y-lo)/r)*18}`).join(" ");const up=ys[ys.length-1]>=ys[0];const col=(up===!!hib)?"var(--grn)":"var(--red)";
return `<svg class="sp" width="80" height="26"><polyline fill="none" stroke="${col}" stroke-width="2" points="${pts}"/></svg>`}
function nav(){const cnt=d=>D.risk.filter(r=>r.month===M[M.length-1]&&(d==="전체"||r.d===d)).length;
document.getElementById("nav").innerHTML=["전체",...D.depts].map(d=>`<button class="${d===dept?"on":""}" onclick="dept='${d}';draw()"><span>${d}</span><span class="b">${cnt(d)}</span></button>`).join("")}
function tabs(){document.getElementById("tabs").innerHTML=["개요","KPI 추이","이슈 이력","변경 로그","리스크","분과 이력"].map(t=>`<button class="${t===tab?"on":""}" onclick="tab='${t}';draw()">${t}</button>`).join("")}
function overview(){const last=M[M.length-1];const k=D.kpi.filter(inD),is=D.issues.filter(inD),ch=D.changes.filter(inD),rk=D.risk.filter(inD);
const open=is.filter(i=>i.s[M.length-1]&&i.s[M.length-1]!=="해결"),long=open.filter(i=>i.age>=2);
let h=`<div class="cards"><div class="card"><div class="k">추적 지표</div><div class="v">${k.length}</div></div><div class="card"><div class="k">${last} 리스크 주의</div><div class="v">${rk.filter(r=>r.month===last).length}</div></div>
<div class="card"><div class="k">미해결·진행 이슈</div><div class="v">${open.length}</div></div><div class="card"><div class="k">2개월 이상 미해결</div><div class="v">${long.length}</div></div><div class="card"><div class="k">변경 기록</div><div class="v">${ch.length}</div></div></div>`;
h+=`<h3>월별 리스크 주의 건수</h3><table><tr><th>분과</th>${M.map(m=>`<th>${m}</th>`).join("")}</tr>`;
for(const d of (dept==="전체"?D.depts:[dept])){h+=`<tr><td>${d}</td>${M.map(m=>{const n=D.risk.filter(r=>r.d===d&&r.month===m).length;return `<td class="n ${n>=10?"bad":n>=5?"mid":""}">${n||""}</td>`}).join("")}</tr>`}
h+=`</table><h3>최근 변경 (${last})</h3>`+chTable(ch.filter(c=>c.month===last));return h}
function kpiView(){const rows=D.kpi.filter(inD).filter(k=>k.n>=1).sort((a,b)=>b.n-a.n||a.d.localeCompare(b.d));
let h=`<input type="search" placeholder="지표·법인 검색" oninput="filt(this.value)"><table id="t"><tr><th>분과</th><th>법인·단위</th><th>지표</th><th>기준</th><th>단위</th>${M.map(m=>`<th>${m}</th>`).join("")}<th>추이</th></tr>`;
for(const k of rows){h+=`<tr><td>${esc(k.d)}</td><td>${esc(k.e.replace(/^\[[^\]]+\]\s*/,""))}</td><td>${esc(k.m)}</td><td>${k.b}</td><td>${esc(k.u)}</td>`+
k.v.map((v,i)=>{const p=k.p[i];let cls="",t="";if(v!=null&&p){const r=v/p;t=` title="계획 ${fm(p)} · 달성률 ${(r*100).toFixed(1)}%"`;if(Math.abs(r-1)>=0.1)cls=((r>1)===!!k.hib)?"good":"bad"}return `<td class="n ${cls}"${t}>${fm(v)}</td>`}).join("")+`<td>${spark(k.v,k.hib)}</td></tr>`}
return h+"</table><p class='muted'>색: 계획 대비 ±10%p 이상(초록=유리, 빨강=불리). 칸에 마우스를 올리면 계획·달성률 표시</p>"}
function issueView(){const rows=D.issues.filter(inD).sort((a,b)=>b.age-a.age);const cls=s=>s==="미해결"?"bad":s==="진행"?"mid":s==="해결"?"good":"";
let h=`<input type="search" placeholder="이슈 검색" oninput="filt(this.value)"><table id="t"><tr><th>분과</th><th>이슈</th>${M.map(m=>`<th>${m}</th>`).join("")}<th>첫 등장</th><th>연속 미해결</th><th>최근 비고</th></tr>`;
for(const i of rows)h+=`<tr><td>${esc(i.d)}</td><td>${esc(i.t)}<div class="muted">${esc(i.k)}</div></td>${i.s.map(s=>`<td class="${cls(s)}">${s}</td>`).join("")}<td>${i.first||""}</td><td class="n ${i.age>=2?"bad":""}">${i.age}</td><td class="muted">${esc(i.note)}</td></tr>`;return h+"</table>"}
function chTable(cs){let h=`<table id="t"><tr><th>월</th><th>분과</th><th>유형</th><th>제목</th><th>내용</th><th>출처</th></tr>`;const c2={"악화":"bad","신규":"mid","개선":"good","해결":"good"};
for(const c of cs)h+=`<tr><td>${c.month}</td><td>${esc(c.dept)}</td><td class="${c2[c.type]||""}">${esc(c.type)}</td><td>${esc(c.title)}</td><td>${esc(c.detail)}</td><td class="muted">${esc(c.source)}</td></tr>`;return h+"</table>"}
function changeView(){return `<input type="search" placeholder="변경 검색" oninput="filt(this.value)">`+chTable(D.changes.filter(inD).slice().sort((a,b)=>b.month.localeCompare(a.month)))}
function riskView(){let h=`<input type="search" placeholder="리스크 검색" oninput="filt(this.value)"><table id="t"><tr><th>월</th><th>기준</th><th>분과</th><th>법인·단위</th><th>지표</th><th>근거</th></tr>`;
for(const r of D.risk.filter(inD).slice().sort((a,b)=>b.month.localeCompare(a.month)))h+=`<tr><td>${r.month}</td><td>${r.c}</td><td>${esc(r.d)}</td><td>${esc(r.e)}</td><td>${esc(r.m)}</td><td>${esc(r.b)}</td></tr>`;
return h+"</table><p class='muted'>기준 1 당월 계획 ±10%p · 2 누계 계획 ±10%p · 3 3개월 연속 악화 · 4 2개월 이상 미해결</p>"}
function histView(){const ds=dept==="전체"?D.depts:[dept];return ds.map(d=>D.hist[d]?`<div class="hist">${esc(D.hist[d])}</div><br>`:"").join("")||"<p class='muted'>등록된 분과 이력 없음</p>"}
function filt(q){q=q.toLowerCase();document.querySelectorAll("#t tr").forEach((tr,i)=>{if(i)tr.style.display=tr.textContent.toLowerCase().includes(q)?"":"none"})}
function draw(){nav();tabs();document.getElementById("view").innerHTML={"개요":overview,"KPI 추이":kpiView,"이슈 이력":issueView,"변경 로그":changeView,"리스크":riskView,"분과 이력":histView}[tab]()}
draw();
</script></body></html>"""


# ------------------------------------------------------------------ 명령

def cmd_report(con, a):
    months, kpi, issues, changes, risks, hist = collect(con, a.date_from, a.to)
    out = Path(a.out_dir); out.mkdir(parents=True, exist_ok=True)
    stem = f"MMR_누적관리_{months[0]}_{months[-1]}"
    write_xlsx(out / f"{stem}.xlsx", months, kpi, issues, changes, risks)
    write_html(out / f"{stem}.html", months, kpi, issues, changes, risks, hist)
    print(f"저장: {out / stem}.xlsx / .html — 지표 {len(kpi)}, 이슈 {len(issues)}, 변경 {len(changes)}, "
          f"리스크 주의 {sum(1 for m in months for r in risks[m] if '주의' in r['judge'])}")


def cmd_dept(con, a):
    months, kpi, issues, changes, risks, _ = collect(con, a.date_from, a.to)
    d = canonical(a.name)
    print(f"## {d} ({months[0]}~{months[-1]})\n\n### KPI 추이\n| 법인·단위 | 지표 | 기준 | " + " | ".join(months) + " | 추세 |")
    print("|" + "---|" * (len(months) + 4))
    for (dd, ent, met, b, unit, hib), mv in sorted(kpi.items()):
        if dd == d:
            vals = [mv.get(m, (None, None))[1] for m in months]
            print(f"| {ent} | {met} ({unit}) | {b} | " + " | ".join("" if v is None else f"{v:,.2f}" for v in vals) + f" | {trend_label(vals, hib)} |")
    print("\n### 이슈 이력\n| 이슈 | " + " | ".join(months) + " | 연속 미해결 |\n|" + "---|" * (len(months) + 2))
    for (dd, ent, key), mv in sorted(issues.items()):
        if dd == d:
            print(f"| {mv[max(mv)][1]} ({key}) | " + " | ".join(mv.get(m, ("",))[0] for m in months) + f" | {issue_age(mv, months)[1]} |")
    print("\n### 변경 로그")
    for c in changes:
        if c["dept"] == d:
            print(f"- {c['month']} [{c['type']}] {c['title']}: {c['detail']} ({c['source']})")


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", default=str(mmr.DEFAULT_DB))
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("load"); p.add_argument("folder"); p.add_argument("--upto", default="")
    p = sub.add_parser("change-add"); p.add_argument("--file", required=True)
    for name in ("report", "dept"):
        p = sub.add_parser(name)
        if name == "dept":
            p.add_argument("name")
        p.add_argument("--to", required=True); p.add_argument("--from", dest="date_from", default="2026-05")
        p.add_argument("--out-dir", default=str(mmr.PROJECT / "outputs" / "mmr" / "track"))
    a = ap.parse_args()
    con = connect(a.db)
    {"load": cmd_load, "change-add": cmd_change_add, "report": cmd_report, "dept": cmd_dept}[a.cmd](con, a)


if __name__ == "__main__":
    main()
