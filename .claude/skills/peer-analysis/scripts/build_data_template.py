"""경쟁사 분석 데이터 입력 양식(xlsx) 생성.

사용법
  python build_data_template.py --out peer_data.xlsx [--quarters 1Q25,2Q25,3Q25,4Q25,1Q26,2Q26]
"""
import argparse

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14)
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEAD = PatternFill("solid", fgColor="D9E1F2")

COMPANIES = ["PAR (SGRO)", "AALI", "LSIP", "DSNG", "TAPG", "STAA"]

PROD_METRICS = [
    ("CPO ASP", "Rp/kg"),
    ("CPO 판매량", "천톤"),
    ("CPO 생산량", "천톤"),
    ("FFB Total", "천톤"),
    ("FFB Inti(Nucleus)", "천톤"),
    ("FFB External / Plasma", "천톤"),
    ("OER", "%"),
    ("KER", "%"),
    ("FFB Yield (Nucleus)", "t/ha"),
    ("식재면적 (Inti)", "ha"),
    ("식재면적 (Plasma)", "ha"),
]

FIN_METRICS = [
    ("매출", "Rp bn"),
    ("EBITDA", "Rp bn"),
    ("영업이익", "Rp bn"),
    ("순이익", "Rp bn"),
    ("Cash cost (CPO 톤당)", "Rp/kg"),
    ("순차입금", "Rp bn"),
    ("자본총계", "Rp bn"),
    ("Capex", "Rp bn"),
]

DERIVED = [
    ("EBITDA 마진", "EBITDA", "매출"),
    ("영업이익률", "영업이익", "매출"),
    ("순이익률", "순이익", "매출"),
    ("순차입금/EBITDA", "순차입금", "EBITDA"),
    ("ROE", "순이익", "자본총계"),
    ("Capex/매출", "Capex", "매출"),
]


def data_sheet(wb, title, metrics, quarters, derived=None):
    ws = wb.create_sheet(title)
    ws["A1"] = title
    ws["A1"].font = TITLE
    ws["A2"] = "노란 셀에 입력. 분기값 기준. 출처·정의 차이는 '정의·출처' 시트에 기록"
    heads = ["회사", "지표", "단위"] + quarters
    for i, h in enumerate(heads):
        c = ws.cell(row=4, column=i + 1, value=h)
        c.fill, c.font = HEAD, BOLD
    r = 5
    rowmap = {}
    for co in COMPANIES:
        for m, unit in metrics:
            ws.cell(row=r, column=1, value=co)
            ws.cell(row=r, column=2, value=m)
            ws.cell(row=r, column=3, value=unit)
            for j in range(len(quarters)):
                c = ws.cell(row=r, column=4 + j)
                c.font, c.fill = BLUE, YELLOW
            rowmap[(co, m)] = r
            r += 1
        for name, num, den in derived or []:
            ws.cell(row=r, column=1, value=co)
            ws.cell(row=r, column=2, value=name)
            ws.cell(row=r, column=3, value="%" if "/EBITDA" not in name else "배")
            for j in range(len(quarters)):
                col = ws.cell(row=4, column=4 + j).column_letter
                n, d = rowmap[(co, num)], rowmap[(co, den)]
                c = ws.cell(row=r, column=4 + j, value=f'=IF(OR({col}{n}="",{col}{d}="",{col}{d}=0),"",{col}{n}/{col}{d})')
                c.number_format = "0.0" if "/EBITDA" in name else "0.0%"
            r += 1
        r += 1
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 24
    ws.freeze_panes = "D5"


def build(out, quarters):
    wb = Workbook()
    g = wb.active
    g.title = "안내"
    g["A1"] = "경쟁사 분석 데이터 입력 양식"
    g["A1"].font = TITLE
    notes = [
        "비교대상: " + ", ".join(COMPANIES),
        "생산지표·재무지표 시트에 분기값 입력 → 보고서(템플릿.md) 표의 원천으로 사용",
        "범례: 파란 글씨=입력값, 검정=시트 내 수식, 노란 배경=사용자 수정 셀",
        "회사별 정의 차이(External vs Plasma, OER 산출 기준, Downstream 포함 매출)는 '정의·출처' 시트에 기록",
    ]
    for i, t in enumerate(notes):
        g[f"A{3 + i}"] = t
    data_sheet(wb, "생산지표", PROD_METRICS, quarters)
    data_sheet(wb, "재무지표", FIN_METRICS, quarters, DERIVED)

    o = wb.create_sheet("회사개요")
    for i, h in enumerate(["회사", "회사명", "설립연도", "재식면적 Inti+Plasma (ha)", "주요 사업장 위치", "Downstream 보유", "출처"]):
        c = o.cell(row=1, column=i + 1, value=h)
        c.fill, c.font = HEAD, BOLD
    for i, co in enumerate(COMPANIES):
        o.cell(row=2 + i, column=1, value=co)
        for j in range(2, 8):
            c = o.cell(row=2 + i, column=j)
            c.font, c.fill = BLUE, YELLOW

    d = wb.create_sheet("정의·출처")
    for i, h in enumerate(["회사", "지표", "정의 / 산출 기준", "출처", "기준일"]):
        c = d.cell(row=1, column=i + 1, value=h)
        c.fill, c.font = HEAD, BOLD
    d["A2"], d["B2"], d["C2"] = "PAR·AALI·LSIP", "FFB External", "3rd party 순수 외부매입"
    d["A3"], d["B3"], d["C3"] = "DSNG·TAPG·STAA", "FFB Plasma", "소농 연계 준자체 물량 (External과 직접 비교 불가)"
    d["A4"], d["B4"], d["C4"] = "PAR", "OER", "mill 공시 기준과 CPO/총FFB 톤수 기준 혼재 — 사용 기준 명기"
    for col, w in zip("ABCDE", (16, 16, 50, 30, 12)):
        d.column_dimensions[col].width = w
    wb.save(out)
    print(f"생성: {out} (분기 {len(quarters)}개)")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", required=True)
    ap.add_argument("--quarters", default="1Q25,2Q25,3Q25,4Q25,1Q26,2Q26")
    a = ap.parse_args()
    build(a.out, [q.strip() for q in a.quarters.split(",")])
