"""FFB 생산성 분석: 데이터 점검, 계절지수, 반기 비중, 센서스 정확도, Rolling 전망, 계획 대비 점검.

방법: 계량 모형이 아니라 과거 3~5개년 월별 실적 패턴 기반 보정 (업무정의서 1.3).

사용법
  python seasonality.py <입력.xlsx> --base-year 2026 --out-dir outputs/ffb-seasonality/2026-08
      [--level region|entity] [--years 3] [--type Inti|all] [--census-col RnD|Census]
      [--no-adjust] [--exclude-years 2024]
  결과: <out-dir>/FFB_분석_<기준>.xlsx, <out-dir>/FFB_분석_<기준>.md
"""
import argparse
import sys
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

OUTLIER_GAP = 0.40      # 동월 평균 대비 ±40% 이상 → 이상치 의심
HIGH, LOW = 115, 85     # 계절지수 강조 기준
TOTAL = "합계"

BOLD = Font(bold=True)
HEAD = PatternFill("solid", fgColor="D9E1F2")
RED = PatternFill("solid", fgColor="F8CBAD")
BLUE = PatternFill("solid", fgColor="BDD7EE")


# ---------------------------------------------------------------- 입력

def rows_of(wb, name):
    if name not in wb.sheetnames:
        return []
    ws = wb[name]
    heads = [c.value for c in ws[1]]
    return [dict(zip(heads, r)) for r in ws.iter_rows(min_row=2, values_only=True) if any(v is not None for v in r)]


def unit_of(r, level):
    if level == "entity" and r.get("법인"):
        return f"{r['지역']}/{r['법인']}"
    return r["지역"]


def load(path, level, typ):
    wb = load_workbook(path, data_only=True)
    act, plan = defaultdict(float), defaultdict(float)
    has_plan = set()
    for r in rows_of(wb, "월별실적"):
        if typ != "all" and (r.get("구분") or "Inti") != typ:
            continue
        y, m = int(r["연도"]), int(r["월"])
        for u in (unit_of(r, level), TOTAL):
            if r.get("FFB실적") is not None:
                act[(u, y, m)] += float(r["FFB실적"])
            if r.get("FFB계획") is not None:
                plan[(u, y, m)] += float(r["FFB계획"])
                has_plan.add((u, y, m))
    census = defaultdict(lambda: {"Census": 0.0, "RnD": 0.0, "n": defaultdict(int)})
    for r in rows_of(wb, "센서스"):
        u = unit_of(r, level)
        if level == "entity" and not r.get("법인"):
            continue  # 법인 단위 분석에서는 법인 단위 센서스만 사용
        key = (int(r["연도"]), str(r["반기"]).upper())
        for col in ("Census", "RnD"):
            if r.get(col) is not None:
                for uu in (u, TOTAL):
                    census[(uu,) + key][col] += float(r[col])
                    census[(uu,) + key]["n"][col] += 1
    history = rows_of(wb, "전망이력")
    return act, plan, has_plan, census, history


# ---------------------------------------------------------------- 계산

def series(act, u, y):
    return [act.get((u, y, m)) for m in range(1, 13)]


def complete(vals):
    return all(v is not None for v in vals)


def analyze(act, plan, has_plan, census, history, base, years, col, adjust, exclude):
    units = sorted({k[0] for k in act if k[0] != TOTAL}) + [TOTAL]
    past = list(range(base - years, base))
    out = dict(units=units, past=past, checks=[], si={}, half={}, var={}, cvr=[], fc={}, plan=[])

    # 1. 데이터 점검
    for u in units:
        seen = {}
        for y in sorted({k[1] for k in act if k[0] == u}):
            s = series(act, u, y)
            miss = [m for m, v in enumerate(s, 1) if v is None]
            if miss and y < base:
                out["checks"].append((u, y, "누락 월", ",".join(map(str, miss))))
            if complete(s):
                key = tuple(round(v, 3) for v in s)
                if key in seen:
                    out["checks"].append((u, y, "복사 오류 의심", f"{seen[key]}년과 12개월 값 동일"))
                seen.setdefault(key, y)
        for m in range(1, 13):
            vals = {y: act.get((u, y, m)) for y in past if act.get((u, y, m)) is not None}
            for y, v in vals.items():
                others = [x for yy, x in vals.items() if yy != y]
                if others:
                    avg = sum(others) / len(others)
                    if avg and abs(v / avg - 1) >= OUTLIER_GAP:
                        out["checks"].append((u, y, "이상치 의심", f"{m}월 {v:,.0f} (타 연도 동월 평균 {avg:,.0f})"))

    # 2. 계절지수 (연도별 월값 ÷ 연간 월평균 × 100 의 평균)
    for u in units:
        per_year = []
        for y in past:
            s = series(act, u, y)
            if complete(s) and sum(s) > 0:
                avg = sum(s) / 12
                per_year.append([v / avg * 100 for v in s])
        if per_year:
            out["si"][u] = ([sum(x[m] for x in per_year) / len(per_year) for m in range(12)], len(per_year))

    # 3. 반기 비중
    for u in units:
        d = {}
        for y in past + [base]:
            s = series(act, u, y)
            if complete(s):
                h1, h2 = sum(s[:6]), sum(s[6:])
                d[y] = (h1, h2, h2 / (h1 + h2))
        hs = [d[y][2] for y in past if y in d]
        hx = [d[y][2] for y in past if y in d and y not in exclude]
        out["half"][u] = dict(by_year=d, avg=sum(hs) / len(hs) if hs else None,
                              avg_ex=sum(hx) / len(hx) if hx else None)

    # 4. 센서스 정확도 VAR% = (실적 − 센서스) ÷ 센서스
    for u in units:
        for h, months in (("SM1", range(1, 7)), ("SM2", range(7, 13))):
            vs = []
            for y in past:
                c = census.get((u, y, h))
                vals = [act.get((u, y, m)) for m in months]
                if c and c["n"][col] and complete(vals) and c[col]:
                    a = sum(vals)
                    v = (a - c[col]) / c[col]
                    vs.append(v)
                    out["var"].setdefault(u, {}).setdefault(h, {})[y] = (c[col], a, v)
            if vs:
                out["var"][u][h]["avg"] = sum(vs) / len(vs)

    # 5. Census vs R&D (기준연도)
    for u in units:
        for h in ("SM1", "SM2"):
            c = census.get((u, base, h))
            if c and c["n"]["Census"] and c["n"]["RnD"] and c["RnD"]:
                out["cvr"].append((u, h, c["Census"], c["RnD"], c["Census"] - c["RnD"], c["Census"] / c["RnD"] - 1))

    # 6. Rolling 전망 (기준연도): 실적 월은 실적, 잔여월은 (보정)센서스를 계절지수로 배분
    for u in units:
        s = series(act, u, base)
        last = max([m for m, v in enumerate(s, 1) if v is not None], default=0)
        si = out["si"].get(u, ([100.0] * 12, 0))[0]
        months_fc, basis = [], []
        ok = True
        for h, rng in (("SM1", range(1, 7)), ("SM2", range(7, 13))):
            if all(s[m - 1] is not None for m in rng):
                months_fc += [s[m - 1] for m in rng]
                basis.append(f"{h} 실적")
                continue
            c = census.get((u, base, h))
            if not c or not c["n"][col]:
                ok = False
                basis.append(f"{h} 센서스 없음")
                months_fc += [s[m - 1] for m in rng]
                continue
            avg_var = out["var"].get(u, {}).get(h, {}).get("avg")
            adj = c[col] * (1 + avg_var) if (adjust and avg_var is not None) else c[col]
            wsum = sum(si[m - 1] for m in rng)
            for m in rng:
                months_fc.append(s[m - 1] if s[m - 1] is not None else adj * si[m - 1] / wsum)
            basis.append(f"{h} {col} 센서스" + (f" × (1 {avg_var:+.1%} 보정)" if adjust and avg_var is not None else ""))
        annual = sum(v for v in months_fc if v is not None) if ok else None
        plan_y = sum(plan.get((u, base, m), 0) for m in range(1, 13)) if any((u, base, m) in has_plan for m in range(1, 13)) else None
        prev = [h for h in history if str(h.get("단위")) == u and str(h.get("기준월", "")).startswith(str(base))]
        prev = sorted(prev, key=lambda h: str(h["기준월"]))[-1] if prev else None
        out["fc"][u] = dict(last=last, months=months_fc, annual=annual, basis=" / ".join(basis), plan=plan_y, prev=prev)
    # 합계는 단위별 전망의 합산 (전사 단일 오차율 미적용)
    parts = [out["fc"][u] for u in units if u != TOTAL]
    if parts and all(p["annual"] is not None for p in parts):
        t = out["fc"][TOTAL]
        t["months"] = [sum(p["months"][i] or 0 for p in parts) for i in range(12)]
        t["annual"] = sum(t["months"])
        t["basis"] = "단위별 전망 합산"

    # 7. 계획 대비 점검 (계획의 하반기 비중 vs 과거 실적 하반기 비중)
    for u in units:
        for y in past + [base]:
            p = [plan.get((u, y, m)) if (u, y, m) in has_plan else None for m in range(1, 13)]
            if complete(p) and sum(p) > 0:
                a = series(act, u, y)
                done = [i for i in range(12) if a[i] is not None]
                ach = sum(a[i] for i in done) / sum(p[i] for i in done) if done else None
                out["plan"].append((u, y, sum(p), sum(p[6:]) / sum(p), ach, out["half"][u]["avg"]))
    return out


# ---------------------------------------------------------------- 출력

def write_xlsx(r, path, base, col):
    wb = Workbook()
    ws = wb.active
    ws.title = "점검"
    table(ws, ["단위", "연도", "유형", "내용"], r["checks"] or [("—", "", "이상 없음", "")])

    ws = wb.create_sheet("계절지수")
    ws["A1"] = f"월별 계절지수 (연간 월평균 = 100, {r['past'][0]}~{r['past'][-1]} 평균). 적색 ≥ {HIGH}, 청색 ≤ {LOW}"
    rows = [[u, n] + [round(x) for x in si] for u, (si, n) in r["si"].items()]
    table(ws, ["단위", "반영 연수"] + [f"{m}월" for m in range(1, 13)], rows, start=3)
    for row in ws.iter_rows(min_row=4, min_col=3):
        for c in row:
            if isinstance(c.value, (int, float)):
                c.fill = RED if c.value >= HIGH else BLUE if c.value <= LOW else PatternFill()

    ws = wb.create_sheet("반기비중")
    yrs = r["past"] + [base]
    rows = []
    for u, d in r["half"].items():
        rows.append([u] + [pct(d["by_year"][y][2]) if y in d["by_year"] else "" for y in yrs]
                    + [pct(d["avg"]), pct(d["avg_ex"])])
    table(ws, ["단위"] + [f"{y} 하반기" for y in yrs] + ["과거 평균", "제외연도 제외 평균"], rows)

    ws = wb.create_sheet("센서스정확도")
    rows = []
    for u, hs in r["var"].items():
        for h, d in hs.items():
            for y, v in sorted((k, v) for k, v in d.items() if k != "avg"):
                rows.append([u, h, y, round(v[0]), round(v[1]), spct(v[2])])
            rows.append([u, h, "평균", "", "", spct(d.get("avg"))])
    table(ws, ["단위", "반기", "연도", f"센서스({col})", "실적", "VAR%"], rows or [("—", "", "", "", "", "데이터 없음")])

    ws = wb.create_sheet("Census_vs_RnD")
    table(ws, ["단위", "반기", "Census", "RnD", "차이(MT)", "차이(%)"],
          [[u, h, round(c), round(d), round(c - d), spct(p)] for u, h, c, d, _, p in r["cvr"]] or [("—", "", "", "", "", "데이터 없음")])

    ws = wb.create_sheet("전망")
    rows = []
    for u, f in r["fc"].items():
        prev = f["prev"]
        chg = (f["annual"] - prev["연간전망"]) if (prev and f["annual"] is not None and prev.get("연간전망")) else None
        rows.append([u, f["last"], round(f["annual"]) if f["annual"] is not None else "산출 불가", f["basis"],
                     round(f["plan"]) if f["plan"] else "", spct(f["annual"] / f["plan"] - 1) if f["plan"] and f["annual"] else "",
                     prev["기준월"] if prev else "", round(chg) if chg is not None else ""]
                    + [round(v) if v is not None else "" for v in f["months"]])
    table(ws, ["단위", "실적 반영 월", "연간 전망", "산출 근거", "연간 계획", "계획 대비", "이전 전망 기준월", "이전 대비 변경"]
          + [f"{m}월" for m in range(1, 13)], rows)

    ws = wb.create_sheet("계획대비")
    table(ws, ["단위", "연도", "연간 계획", "계획 하반기 비중", "실적 반영월 달성률", "과거 실적 하반기 비중"],
          [[u, y, round(p), pct(h2), pct(a), pct(hist)] for u, y, p, h2, a, hist in r["plan"]] or [("—", "", "", "", "", "계획 데이터 없음")])
    wb.save(path)


def table(ws, heads, rows, start=1):
    for j, h in enumerate(heads):
        c = ws.cell(row=start, column=j + 1, value=h)
        c.font, c.fill = BOLD, HEAD
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            ws.cell(row=start + 1 + i, column=j + 1, value=v)
    ws.column_dimensions["A"].width = 18


def pct(v):
    return "" if v is None else f"{v:.1%}"


def spct(v):
    """부호 표시 백분율 (VAR%, 차이율)."""
    return "" if v is None else f"{v:+.1%}"


def write_md(r, path, base, col, level):
    L = [f"# FFB 생산성 분석 요약 ({base}년 기준)", "",
         f"- 분석 단위: {'지역' if level == 'region' else '지역/법인'} | 과거 기준: {r['past'][0]}~{r['past'][-1]} | 센서스 기준: {col}",
         "- 방법: 과거 월별 실적 패턴(계절지수·반기 비중·센서스 오차율) 기반 보정. 계량 모형 아님.", ""]
    L += ["## 1. 데이터 점검", ""]
    L += [f"- {u} {y}: {t} — {d}" for u, y, t, d in r["checks"]] or ["- 이상 없음"]
    L += ["", "## 2. 월별 계절지수 (연간 월평균 = 100)", "",
          "| 단위 | " + " | ".join(f"{m}월" for m in range(1, 13)) + " |", "|---" * 13 + "|"]
    for u, (si, _) in r["si"].items():
        L.append(f"| {u} | " + " | ".join(f"**{x:.0f}**" if x >= HIGH or x <= LOW else f"{x:.0f}" for x in si) + " |")
    L += [f"", f"※ 굵은 글씨: {HIGH} 이상 또는 {LOW} 이하", "", "## 3. 하반기 비중", "",
          "| 단위 | " + " | ".join(str(y) for y in r["past"] + [base]) + " | 과거 평균 | 제외연도 제외 평균 |",
          "|---" * (len(r["past"]) + 4) + "|"]
    for u, d in r["half"].items():
        L.append(f"| {u} | " + " | ".join(pct(d["by_year"][y][2]) if y in d["by_year"] else "—" for y in r["past"] + [base])
                 + f" | {pct(d['avg']) or '—'} | {pct(d['avg_ex']) or '—'} |")
    L += ["", "## 4. 센서스 정확도 (VAR% = (실적 − 센서스) ÷ 센서스)", "", "| 단위 | 반기 | " + " | ".join(map(str, r["past"])) + " | 평균 |",
          "|---" * (len(r["past"]) + 3) + "|"]
    for u, hs in r["var"].items():
        for h, d in hs.items():
            L.append(f"| {u} | {h} | " + " | ".join(spct(d[y][2]) if y in d else "—" for y in r["past"]) + f" | {spct(d.get('avg'))} |")
    if r["cvr"]:
        L += ["", f"## 5. Census vs R&D ({base}년)", "", "| 단위 | 반기 | Census | RnD | 차이(MT) | 차이(%) |", "|---|---|---|---|---|---|"]
        L += [f"| {u} | {h} | {c:,.0f} | {d:,.0f} | {x:+,.0f} | {spct(p)} |" for u, h, c, d, x, p in r["cvr"]]
    L += ["", f"## 6. {base}년 연간 전망 (Rolling)", "", "| 단위 | 실적 반영 월 | 연간 전망 | 연간 계획 | 계획 대비 | 이전 대비 변경 | 산출 근거 |",
          "|---|---|---|---|---|---|---|"]
    for u, f in r["fc"].items():
        prev = f["prev"]
        chg = f"{f['annual'] - prev['연간전망']:+,.0f} ({prev['기준월']} 대비)" if prev and f["annual"] is not None and prev.get("연간전망") else "—"
        L.append(f"| {u} | {f['last']}월 | {f['annual']:,.0f} | " if f["annual"] is not None else f"| {u} | {f['last']}월 | 산출 불가 | ")
        L[-1] += (f"{f['plan']:,.0f} | {spct(f['annual'] / f['plan'] - 1)} | " if f["plan"] and f["annual"] else "— | — | ") + f"{chg} | {f['basis']} |"
    if r["plan"]:
        L += ["", "## 7. 계획 대비 점검", "", "| 단위 | 연도 | 연간 계획 | 계획 하반기 비중 | 실적 반영월 달성률 | 과거 실적 하반기 비중 |", "|---|---|---|---|---|---|"]
        L += [f"| {u} | {y} | {p:,.0f} | {pct(h2)} | {pct(a) or '—'} | {pct(hist) or '—'} |" for u, y, p, h2, a, hist in r["plan"]]
    Path(path).write_text("\n".join(L) + "\n", encoding="utf-8")


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("--base-year", type=int, required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--level", choices=["region", "entity"], default="region")
    ap.add_argument("--years", type=int, default=3)
    ap.add_argument("--type", default="Inti")
    ap.add_argument("--census-col", choices=["RnD", "Census"], default="RnD")
    ap.add_argument("--no-adjust", action="store_true", help="센서스 오차율 보정 미적용")
    ap.add_argument("--exclude-years", default="", help="반기 비중 평균에서 제외할 연도 (예: 2024)")
    a = ap.parse_args()
    exclude = {int(x) for x in a.exclude_years.split(",") if x.strip()}
    data = load(a.input, a.level, a.type)
    r = analyze(*data, a.base_year, a.years, a.census_col, not a.no_adjust, exclude)
    Path(a.out_dir).mkdir(parents=True, exist_ok=True)
    stem = f"FFB_분석_{a.base_year}_{a.level}"
    write_xlsx(r, Path(a.out_dir) / f"{stem}.xlsx", a.base_year, a.census_col)
    write_md(r, Path(a.out_dir) / f"{stem}.md", a.base_year, a.census_col, a.level)
    print(f"생성: {Path(a.out_dir) / stem}.xlsx / .md (단위 {len(r['units'])}개, 점검 {len(r['checks'])}건)")


if __name__ == "__main__":
    main()
