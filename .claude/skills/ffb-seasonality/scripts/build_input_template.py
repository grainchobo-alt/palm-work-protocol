"""FFB 생산성 분석 표준 입력 양식(xlsx) 생성.

사용법
  python build_input_template.py --out ffb_input.xlsx
"""
import argparse

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14)
HEAD = PatternFill("solid", fgColor="D9E1F2")

SHEETS = {
    "월별실적": ["연도", "월", "지역", "법인", "농장", "구분", "FFB실적", "FFB계획"],
    "센서스": ["연도", "반기", "지역", "법인", "Census", "RnD", "비고"],
    "전망이력": ["기준월", "단위", "연간전망", "사유"],
}

GUIDE = [
    "FFB 생산성 분석 입력 양식 (월별 1행, 단위: MT)",
    "월별실적: 연도(YYYY), 월(1~12), 지역(수마트라/칼리만탄 등), 법인, 농장, 구분(Inti/Plasma), FFB실적, FFB계획",
    "  - 법인·농장은 --level entity 분석 시 사용. 지역 단위만 분석하면 빈칸 가능",
    "  - 구분 기본 분석 대상은 Inti (seasonality.py --type all 로 전체 포함)",
    "센서스: 연도, 반기(SM1/SM2), 지역, 법인(법인 단위 센서스일 때만), Census(농장 산출), RnD(본사 R&D 산출)",
    "전망이력: 기준월(YYYY-MM), 단위(지역명 또는 '지역/법인', 합계는 '합계'), 연간전망, 사유 — 이전 전망 대비 변경 폭 산출용",
    "원천 자료 예: 2026_PT_PAR_CENSUS_결과.xlsx, PRODUKSI 2023-2025 SENSUS.xlsx",
]


def build(out):
    wb = Workbook()
    g = wb.active
    g.title = "안내"
    for i, t in enumerate(GUIDE):
        g[f"A{1 + i}"] = t
    g["A1"].font = TITLE
    g.column_dimensions["A"].width = 120
    for name, heads in SHEETS.items():
        ws = wb.create_sheet(name)
        for j, h in enumerate(heads):
            c = ws.cell(row=1, column=j + 1, value=h)
            c.font, c.fill = BOLD, HEAD
            ws.column_dimensions[c.column_letter].width = 14
        ws.freeze_panes = "A2"
    wb.save(out)
    print(f"생성: {out}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", required=True)
    build(ap.parse_args().out)
