"""팜 농장 DCF 엑셀 양식 생성·검증 스크립트.

사용법
  python build_model.py --out 양식.xlsx                 빈 양식 생성
  python build_model.py --out 샘플.xlsx --sample        검증용 가상값이 들어간 양식 생성
  python build_model.py --check 파일.xlsx [--recalc 재계산본.xlsx]
                                                        입력값으로 독립 계산(엔진) 후 결과 출력,
                                                        재계산본이 있으면 엑셀 수식 결과와 대조
  python build_model.py --sensitivity 파일.xlsx         CPO 가격 × WACC 민감도 표 기록

모델 구조와 선택 기준은 ../방법론.md 참조.
"""
import argparse
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

BLUE = Font(color="0000FF")
BLACK = Font(color="000000")
GREEN = Font(color="006100")
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14)
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEAD = PatternFill("solid", fgColor="D9E1F2")

FIRST_YCOL = 4  # 연도 열 시작 (D)
LAND_ROW0 = 5   # Land 시트 첫 데이터 행
YC_ROW0 = 5     # YieldCurve 수령 0 행
YC_MAXAGE = 40


def ycol(t):
    """t(1부터)번째 연도의 열 문자."""
    return get_column_letter(FIRST_YCOL + t - 1)


def put_input(ws, ref, value=None):
    c = ws[ref]
    if value is not None:
        c.value = value
    c.font = BLUE
    c.fill = YELLOW
    return c


def put_formula(ws, ref, formula):
    c = ws[ref]
    c.value = formula
    c.font = GREEN if "!" in formula else BLACK
    return c


def add_name(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def header(ws, title, sub):
    ws["A1"] = title
    ws["A1"].font = TITLE
    ws["A2"] = sub
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 14


def year_header(ws, n):
    ws["A4"], ws["B4"], ws["C4"] = "항목", "단위", "비고"
    for t in range(1, n + 1):
        col = ycol(t)
        put_formula(ws, f"{col}4", "=StartYear" if t == 1 else f"={ycol(t - 1)}4+1")
        ws[f"{col}5"] = t
        ws[f"{col}5"].font = Font(color="808080")
        ws.column_dimensions[col].width = 12
    ws["A5"] = "기간 t"
    for c in ws[4]:
        c.fill = HEAD
        if c.column < FIRST_YCOL:
            c.font = BOLD


# ---------------------------------------------------------------- 시트 생성

CONTROL = [
    # (행, 이름, 라벨, 단위, 비고)
    (5, "ProjectName", "프로젝트명", "", ""),
    (6, "StartYear", "예측 시작연도", "년", ""),
    (7, "Scenario", "가격·수율 시나리오", "1/2/3", "1=Base, 2=Upside, 3=Downside"),
    (8, "Climate", "기후 시나리오", "1/2/3", "1=Normal, 2=Mild, 3=Severe"),
    (9, "ReplantMethod", "재식재 방식", "1/2", "1=수령 기준 자동(Cutoff), 2=블록별 지정연도(Land I열)"),
    (10, "TVMethod", "TV 방식", "1/2", "1=영구성장(Gordon), 2=미적용(예측기간 내 재식재 사이클 반영)"),
    (11, "WACC", "할인율(WACC)", "%", "프로젝트별 입력. 기본값 없음"),
    (12, "TG", "영구성장률", "%", "TV 방식 1일 때 사용"),
    (13, "TaxRate", "법인세율", "%", ""),
    (14, "FX_IDR", "환율 IDR/USD", "IDR", ""),
    (15, "FX_KRW", "환율 KRW/USD", "KRW", ""),
    (16, "NetDebt", "순차입금", "USD mn", "인수 시 EV → 지분가치 조정"),
    (17, "InitInv", "초기 투자액(인수가·투자비)", "USD mn", "NPV·IRR 산출용. 0이면 미산출"),
]

# Assumption: 시나리오별(Base/Up/Down) 항목
ASSUMP_SCEN = [
    (6, "CPO_P0", "CPO 판가 (시작연도)", "USD/t"),
    (7, "CPO_G", "CPO 판가 상승률", "%/년"),
    (8, "PK_P0", "PK 판가 (시작연도)", "USD/t"),
    (9, "PK_G", "PK 판가 상승률", "%/년"),
    (10, "FFB_P0", "FFB 매입단가 (Plasma·외부, 시작연도)", "USD/t"),
    (11, "FFB_G", "FFB 매입단가 상승률", "%/년"),
    (12, "YieldF", "수율 시나리오 계수", "배"),
]
# Assumption: 기후 시나리오(Normal/Mild/Severe)
ASSUMP_CLIMATE_ROW = 15
# Assumption: 단일 값 항목
ASSUMP_SINGLE = [
    (18, "Deduct", "판매 공제율 (수출세·Levy 등)", "% 매출"),
    (19, "OER", "OER (CPO 착유율)", "%"),
    (20, "KER", "KER (PK 착유율)", "%"),
    (21, "MillCap", "Mill 처리능력", "t FFB/년", "빈칸이면 점검 생략"),
    (22, "PlasmaW", "Plasma Yield 가중치 (Nucleus 대비)", "배"),
    (23, "MatAge", "성숙 개시 수령", "년", "이 수령부터 성숙 면적"),
    (24, "Cutoff", "재식재 기준 수령", "년", "재식재 방식 1에서 사용"),
    (25, "DeclAge", "수율 감소 시작 수령", "년", "이 수령 초과분부터 감소"),
    (26, "DeclRate", "수령 후반 연 감소율", "%/년"),
    (27, "Infl", "원가 물가상승률", "%/년"),
    (28, "C_Field", "농장 유지비 (성숙 ha당)", "USD/ha/년"),
    (29, "C_Harvest", "수확·운반비 (Inti FFB 톤당)", "USD/t"),
    (30, "C_Mill", "Mill 가공비 (처리 FFB 톤당)", "USD/t"),
    (31, "C_GA", "관리비 (고정)", "USD mn/년"),
    (32, "X_Dev", "식재·재식재 개발비 (ha당, 식재연도)", "USD/ha"),
    (33, "X_Immat", "미성숙 관리비 (ha당, 자본화)", "USD/ha/년"),
    (34, "X_Maint", "유지 Capex (성숙 ha당)", "USD/ha/년"),
    (35, "DepYears", "신규 Capex 감가상각 연수", "년"),
    (36, "NWCPct", "운전자본 (순매출 대비)", "%"),
]


def build_control(wb):
    ws = wb.active
    ws.title = "Control"
    header(ws, "Control", "시나리오 스위치와 핵심 입력. 노란 셀만 수정")
    ws["A4"], ws["B4"], ws["C4"], ws["D4"] = "항목", "단위", "값", "설명"
    for c in ws[4]:
        c.fill, c.font = HEAD, BOLD
    switches = {"Scenario": 1, "Climate": 1, "ReplantMethod": 1, "TVMethod": 1}
    for row, name, label, unit, note in CONTROL:
        ws[f"A{row}"], ws[f"B{row}"], ws[f"D{row}"] = label, unit, note
        put_input(ws, f"C{row}", switches.get(name))
        add_name(wb, name, f"Control!$C${row}")
    ws.column_dimensions["D"].width = 60
    for r in (11, 12, 13):
        ws[f"C{r}"].number_format = "0.00%"


def build_assumption(wb):
    ws = wb.create_sheet("Assumption")
    header(ws, "Assumption", "가정과 근거. 시나리오 열은 Control 스위치로 선택")
    ws["A5"], ws["B5"], ws["C5"], ws["D5"], ws["E5"], ws["F5"], ws["G5"] = (
        "시나리오 항목", "단위", "Base", "Upside", "Downside", "선택값", "근거")
    for c in ws[5]:
        c.fill, c.font = HEAD, BOLD
    for row, name, label, unit in ASSUMP_SCEN:
        ws[f"A{row}"], ws[f"B{row}"] = label, unit
        for col in "CDE":
            put_input(ws, f"{col}{row}")
        put_formula(ws, f"F{row}", f"=CHOOSE(Scenario,C{row},D{row},E{row})")
        put_input(ws, f"G{row}")
        add_name(wb, name, f"Assumption!$F${row}")

    r = ASSUMP_CLIMATE_ROW
    ws[f"A{r - 1}"], ws[f"C{r - 1}"], ws[f"D{r - 1}"], ws[f"E{r - 1}"], ws[f"F{r - 1}"] = (
        "기후 시나리오", "Normal", "Mild", "Severe", "선택값")
    for c in ws[r - 1]:
        c.fill, c.font = HEAD, BOLD
    ws[f"A{r}"], ws[f"B{r}"] = "수율 계수", "배"
    for col in "CDE":
        put_input(ws, f"{col}{r}")
    put_formula(ws, f"F{r}", f"=CHOOSE(Climate,C{r},D{r},E{r})")
    put_input(ws, f"G{r}")
    add_name(wb, "ClimF", f"Assumption!$F${r}")

    ws["A17"], ws["B17"], ws["C17"], ws["G17"] = "단일 항목", "단위", "값", "근거"
    for c in ws[17]:
        c.fill, c.font = HEAD, BOLD
    for item in ASSUMP_SINGLE:
        row, name, label, unit = item[:4]
        ws[f"A{row}"], ws[f"B{row}"] = label, unit
        put_input(ws, f"C{row}")
        put_input(ws, f"G{row}", item[4] if len(item) > 4 else None)
        add_name(wb, name, f"Assumption!$C${row}")
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["G"].width = 40


def build_yieldcurve(wb):
    ws = wb.create_sheet("YieldCurve")
    header(ws, "YieldCurve", "수령별 FFB 수율 (t/ha/년). 토양 코드 1·2·3은 Land E열과 대응")
    ws["A4"], ws["B4"], ws["C4"], ws["D4"], ws["E4"], ws["F4"] = (
        "수령", "", "토양 1", "토양 2", "토양 3", "근거")
    for c in ws[4]:
        c.fill, c.font = HEAD, BOLD
    for age in range(YC_MAXAGE + 1):
        r = YC_ROW0 + age
        ws[f"A{r}"] = age
        for col in "CDE":
            put_input(ws, f"{col}{r}")
    put_input(ws, "F5")
    ws.column_dimensions["F"].width = 50


def build_land(wb, nblocks):
    ws = wb.create_sheet("Land")
    header(ws, "Land", "블록별 면적·식재연도·토양. 블록당 1행")
    cols = ["No", "Estate", "Block", "구분(Inti/Plasma)", "토양(1/2/3)", "식재연도",
            "면적(ha)", "실적 보정계수", "재식재 지정연도", "비고"]
    for i, h in enumerate(cols):
        c = ws.cell(row=4, column=i + 1, value=h)
        c.fill, c.font = HEAD, BOLD
    for i in range(nblocks):
        r = LAND_ROW0 + i
        ws[f"A{r}"] = i + 1
        for col in "BCDEFGHIJ":
            put_input(ws, f"{col}{r}")
    for col, w in zip("BCDEFGHIJ", (12, 10, 16, 11, 10, 11, 13, 15, 30)):
        ws.column_dimensions[col].width = w


def land_rng(col, nblocks):
    return f"Land!${col}${LAND_ROW0}:${col}${LAND_ROW0 + nblocks - 1}"


def build_age(wb, nblocks, n):
    ws = wb.create_sheet("Age")
    header(ws, "Age", "블록별 유효 수령. -1 = 미식재·빈 행. 재식재 시 0으로 초기화")
    year_header(ws, n)
    for i in range(nblocks):
        r = LAND_ROW0 + i + 1  # 행 6부터 (5는 기간 t)
        lr = LAND_ROW0 + i
        put_formula(ws, f"A{r}", f"=Land!C{lr}")
        for t in range(1, n + 1):
            col = ycol(t)
            f = (f'=IF(OR(Land!$G{lr}="",{col}$4<Land!$F{lr}),-1,'
                 f'IF(ReplantMethod=1,MOD({col}$4-Land!$F{lr},Cutoff),'
                 f'IF(AND(Land!$I{lr}<>"",{col}$4>=Land!$I{lr}),{col}$4-Land!$I{lr},{col}$4-Land!$F{lr})))')
            put_formula(ws, f"{col}{r}", f)


def build_ffb(wb, nblocks, n):
    ws = wb.create_sheet("FFB")
    header(ws, "FFB", "블록별 FFB 생산량 (t) = 면적 × 수율(토양·수령) × 보정계수 × Plasma 가중치 × 기후·시나리오 계수")
    year_header(ws, n)
    yc = f"YieldCurve!$C${YC_ROW0}:$E${YC_ROW0 + YC_MAXAGE}"
    for i in range(nblocks):
        r = LAND_ROW0 + i + 1
        lr = LAND_ROW0 + i
        put_formula(ws, f"A{r}", f"=Land!C{lr}")
        for t in range(1, n + 1):
            col = ycol(t)
            age = f"Age!{col}{r}"
            f = (f'=IF({age}<0,0,Land!$G{lr}*IF(Land!$H{lr}="",1,Land!$H{lr})'
                 f'*IF(Land!$D{lr}="Plasma",PlasmaW,1)*ClimF*YieldF'
                 f'*IF({age}<=DeclAge,INDEX({yc},MIN({age},{YC_MAXAGE})+1,Land!$E{lr}),'
                 f'INDEX({yc},DeclAge+1,Land!$E{lr})*(1-DeclRate)^({age}-DeclAge)))')
            put_formula(ws, f"{col}{r}", f)


# 연도별 계산 시트 행 정의: (행, 키, 라벨, 단위, 수식 생성 함수 또는 None=입력)
def ops_rows(nblocks):
    land_d = land_rng("D", nblocks)
    land_g = land_rng("G", nblocks)
    r0, r1 = LAND_ROW0 + 1, LAND_ROW0 + nblocks

    def age(c):
        return f"Age!{c}${r0}:{c}${r1}"

    def ffb(c):
        return f"FFB!{c}${r0}:{c}${r1}"

    return [
        ("h", "생산"),
        ("inti_ffb", "Inti FFB", "t", lambda c, p, t: f'=SUMPRODUCT(({land_d}="Inti")*{ffb(c)})'),
        ("plasma_ffb", "Plasma FFB (매입)", "t", lambda c, p, t: f'=SUMPRODUCT(({land_d}="Plasma")*{ffb(c)})'),
        ("ext_ffb", "외부매입 FFB", "t", None),
        ("tot_ffb", "Mill 투입 FFB 합계", "t", lambda c, p, t: f"={c}{{inti_ffb}}+{c}{{plasma_ffb}}+{c}{{ext_ffb}}"),
        ("cap_chk", "Mill 처리능력 초과 (점검)", "t", lambda c, p, t: f'=IF(MillCap="",0,MAX(0,{c}{{tot_ffb}}-MillCap))'),
        ("cpo", "CPO 생산", "t", lambda c, p, t: f"={c}{{tot_ffb}}*OER"),
        ("pk", "PK 생산", "t", lambda c, p, t: f"={c}{{tot_ffb}}*KER"),
        ("mat_ha", "Inti 성숙 면적", "ha", lambda c, p, t: f'=SUMPRODUCT(({land_d}="Inti")*({age(c)}>=MatAge)*{land_g})'),
        ("imm_ha", "Inti 미성숙 면적", "ha", lambda c, p, t: f'=SUMPRODUCT(({land_d}="Inti")*({age(c)}>=1)*({age(c)}<MatAge)*{land_g})'),
        ("plant_ha", "Inti 식재·재식재 면적", "ha", lambda c, p, t: f'=SUMPRODUCT(({land_d}="Inti")*({age(c)}=0)*{land_g})'),
        ("inti_yield", "Inti 성숙 ha당 수율", "t/ha", lambda c, p, t: f"=IF({c}{{mat_ha}}>0,{c}{{inti_ffb}}/{c}{{mat_ha}},0)"),
        ("h", "가격·지수"),
        ("cpo_p", "CPO 판가", "USD/t", lambda c, p, t: f"=CPO_P0*(1+CPO_G)^({c}$5-1)"),
        ("pk_p", "PK 판가", "USD/t", lambda c, p, t: f"=PK_P0*(1+PK_G)^({c}$5-1)"),
        ("ffb_p", "FFB 매입단가", "USD/t", lambda c, p, t: f"=FFB_P0*(1+FFB_G)^({c}$5-1)"),
        ("idx", "원가 물가지수", "배", lambda c, p, t: f"=(1+Infl)^({c}$5-1)"),
        ("h", "손익 (USD)"),
        ("rev_cpo", "CPO 매출", "USD", lambda c, p, t: f"={c}{{cpo}}*{c}{{cpo_p}}"),
        ("rev_pk", "PK 매출", "USD", lambda c, p, t: f"={c}{{pk}}*{c}{{pk_p}}"),
        ("deduct", "판매 공제 (수출세·Levy 등)", "USD", lambda c, p, t: f"=-({c}{{rev_cpo}}+{c}{{rev_pk}})*Deduct"),
        ("rev", "순매출", "USD", lambda c, p, t: f"={c}{{rev_cpo}}+{c}{{rev_pk}}+{c}{{deduct}}"),
        ("c_field", "농장 유지비", "USD", lambda c, p, t: f"=-{c}{{mat_ha}}*C_Field*{c}{{idx}}"),
        ("c_harv", "수확·운반비", "USD", lambda c, p, t: f"=-{c}{{inti_ffb}}*C_Harvest*{c}{{idx}}"),
        ("c_ffb", "FFB 매입비 (Plasma·외부)", "USD", lambda c, p, t: f"=-({c}{{plasma_ffb}}+{c}{{ext_ffb}})*{c}{{ffb_p}}"),
        ("c_mill", "Mill 가공비", "USD", lambda c, p, t: f"=-{c}{{tot_ffb}}*C_Mill*{c}{{idx}}"),
        ("c_ga", "관리비", "USD", lambda c, p, t: f"=-C_GA*1000000*{c}{{idx}}"),
        ("ebitda", "EBITDA", "USD", lambda c, p, t: f"=SUM({c}{{rev}}:{c}{{c_ga}})"),
        ("h", "Capex·감가상각 (USD)"),
        ("x_dev", "식재·재식재 개발비", "USD", lambda c, p, t: f"={c}{{plant_ha}}*X_Dev*{c}{{idx}}"),
        ("x_imm", "미성숙 관리비 (자본화)", "USD", lambda c, p, t: f"={c}{{imm_ha}}*X_Immat*{c}{{idx}}"),
        ("x_maint", "유지 Capex", "USD", lambda c, p, t: f"={c}{{mat_ha}}*X_Maint*{c}{{idx}}"),
        ("x_mill", "Mill·인프라 Capex", "USD mn", None),
        ("capex", "Capex 합계", "USD", lambda c, p, t: f"={c}{{x_dev}}+{c}{{x_imm}}+{c}{{x_maint}}+{c}{{x_mill}}*1000000"),
        ("cum_capex", "누적 신규 Capex", "USD", lambda c, p, t: f"={c}{{capex}}" if t == 1 else f"={p}{{cum_capex}}+{c}{{capex}}"),
        ("da_exist", "기존 자산 감가상각", "USD mn", None),
        ("da", "감가상각 합계", "USD",
         lambda c, p, t: f"=({c}{{cum_capex}}-IF({c}$5>DepYears,INDEX(${ycol(1)}{{cum_capex}}:{c}{{cum_capex}},1,{c}$5-DepYears),0))/DepYears+{c}{{da_exist}}*1000000"),
        ("h", "현금흐름 (USD)"),
        ("ebit", "EBIT", "USD", lambda c, p, t: f"={c}{{ebitda}}-{c}{{da}}"),
        ("tax", "법인세", "USD", lambda c, p, t: f"=-MAX(0,{c}{{ebit}})*TaxRate"),
        ("nwc", "운전자본", "USD", lambda c, p, t: f"={c}{{rev}}*NWCPct"),
        ("d_nwc", "운전자본 증감", "USD", lambda c, p, t: "=0" if t == 1 else f"={c}{{nwc}}-{p}{{nwc}}"),
        ("fcff", "FCFF", "USD", lambda c, p, t: f"={c}{{ebit}}+{c}{{tax}}+{c}{{da}}-{c}{{capex}}-{c}{{d_nwc}}"),
        ("df", "할인계수 (Mid-year)", "배", lambda c, p, t: f"=1/(1+WACC)^({c}$5-0.5)"),
        ("pv", "FCFF 현재가치", "USD", lambda c, p, t: f"={c}{{fcff}}*{c}{{df}}"),
    ]


def build_ops(wb, nblocks, n):
    ws = wb.create_sheet("Calc")
    header(ws, "Calc", "생산 → 매출 → 원가 → Capex → FCFF. 입력 행(노란 셀)만 수정")
    year_header(ws, n)
    rows = ops_rows(nblocks)
    rownum, r = {}, 7
    for item in rows:
        if item[0] != "h":
            rownum[item[0]] = r
        r += 1
    r = 7
    for item in rows:
        if item[0] == "h":
            ws[f"A{r}"] = item[1]
            ws[f"A{r}"].font = BOLD
            r += 1
            continue
        key, label, unit, fn = item
        ws[f"A{r}"], ws[f"B{r}"] = label, unit
        for t in range(1, n + 1):
            c, p = ycol(t), ycol(t - 1) if t > 1 else None
            if fn is None:
                put_input(ws, f"{c}{r}")
            else:
                put_formula(ws, f"{c}{r}", fn(c, p, t).format(**rownum))
            ws[f"{c}{r}"].number_format = "#,##0"
        r += 1
    for key in ("cpo_p", "pk_p", "ffb_p", "inti_yield"):
        for t in range(1, n + 1):
            ws[f"{ycol(t)}{rownum[key]}"].number_format = "#,##0.0"
    for key in ("idx", "df"):
        for t in range(1, n + 1):
            ws[f"{ycol(t)}{rownum[key]}"].number_format = "0.000"
    return rownum


def build_dcf(wb, rownum, n):
    ws = wb.create_sheet("DCF")
    header(ws, "DCF", "EV·지분가치·NPV·IRR")
    last = ycol(n)
    rng = lambda k: f"Calc!${ycol(1)}${rownum[k]}:${last}${rownum[k]}"
    items = [
        (5, "PV_FCFF", "예측기간 FCFF 현재가치 합계", "USD mn", f"=SUM({rng('pv')})/1000000"),
        (6, "TV", "TV (예측기간 말)", "USD mn",
         f"=IF(TVMethod=1,Calc!{last}{rownum['fcff']}*(1+TG)/(WACC-TG)/1000000,0)"),
        (7, "PV_TV", "TV 현재가치", "USD mn", f"=TV/(1+WACC)^{n}"),
        (8, "EV", "EV (기업가치)", "USD mn", "=PV_FCFF+PV_TV"),
        (9, "Equity", "지분가치 (EV − 순차입금)", "USD mn", "=EV-NetDebt"),
        (10, "NPV", "NPV (EV − 초기 투자액)", "USD mn", '=IF(InitInv>0,EV-InitInv,"n/a")'),
        (11, "IRR", "IRR (연말 기준, TV 포함)", "%",
         '=IF(InitInv>0,IF(SUM(C15:{e}15)<=0,"미회수",IFERROR(IRR(C15:{e}15),"산출 불가")),"n/a")'.format(
             e=get_column_letter(3 + n))),
        (12, "Payback", "단순 회수기간 (누적 현금흐름 음수 연수)", "년",
         '=IF(InitInv>0,IF(' + get_column_letter(3 + n) + '16>=0,COUNTIF(D16:' + get_column_letter(3 + n) + '16,"<0"),"미회수"),"n/a")'),
    ]
    ws["A4"], ws["B4"], ws["C4"] = "항목", "단위", "값"
    for c in ws[4]:
        c.fill, c.font = HEAD, BOLD
    for row, name, label, unit, f in items:
        ws[f"A{row}"], ws[f"B{row}"] = label, unit
        put_formula(ws, f"C{row}", f)
        ws[f"C{row}"].number_format = "#,##0.0"
        add_name(wb, name, f"DCF!$C${row}")
    ws["C11"].number_format = "0.0%"

    ws["A14"] = "IRR·회수기간용 현금흐름 (USD mn)"
    ws["A14"].font = BOLD
    ws["A15"], ws["A16"] = "현금흐름 (0년 = −초기 투자액, 말년 TV 포함)", "누적 현금흐름"
    put_formula(ws, "C15", "=-InitInv")
    put_formula(ws, "C16", "=C15")
    for t in range(1, n + 1):
        col = get_column_letter(3 + t)
        src = f"Calc!{ycol(t)}{rownum['fcff']}/1000000"
        put_formula(ws, f"{col}15", f"={src}+TV" if t == n else f"={src}")
        put_formula(ws, f"{col}16", f"={get_column_letter(2 + t)}16+{col}15")
        ws[f"{col}15"].number_format = ws[f"{col}16"].number_format = "#,##0.0"
    ws["A18"] = "주: TV는 예측기간 말 시점으로 할인. IRR은 연말 현금흐름 기준이며 EV(Mid-year)와 시점 기준이 다름."


def build_dashboard(wb):
    ws = wb.create_sheet("Dashboard", 0)
    header(ws, "Dashboard", "핵심 결과. 수정은 Control·Assumption·Land·YieldCurve·Calc 노란 셀에서")
    put_formula(ws, "A2", '="프로젝트: "&IF(ProjectName="","(미입력)",ProjectName)')
    ws["A4"], ws["B4"], ws["C4"], ws["D4"], ws["E4"] = "지표", "USD mn", "IDR bn", "KRW 억원", "비고"
    for c in ws[4]:
        c.fill, c.font = HEAD, BOLD
    for r, label, name in ((5, "EV", "EV"), (6, "지분가치", "Equity"), (7, "NPV", "NPV")):
        ws[f"A{r}"] = label
        put_formula(ws, f"B{r}", f"={name}")
        put_formula(ws, f"C{r}", f'=IF(ISNUMBER({name}),{name}*FX_IDR/1000,"n/a")')
        put_formula(ws, f"D{r}", f'=IF(ISNUMBER({name}),{name}*FX_KRW/100,"n/a")')
        for col in "BCD":
            ws[f"{col}{r}"].number_format = "#,##0.0"
    ws["A8"] = "IRR"
    put_formula(ws, "B8", "=IRR")
    ws["B8"].number_format = "0.0%"
    put_formula(ws, "E8", '=IF(ISNUMBER(IRR),IF(IRR>=WACC,"WACC 상회","WACC 미달"),"")')
    ws["A9"] = "단순 회수기간 (년)"
    put_formula(ws, "B9", "=Payback")
    ws["A11"] = "적용 시나리오"
    put_formula(ws, "B11", '=CHOOSE(Scenario,"Base","Upside","Downside")&" / "&CHOOSE(Climate,"Normal","Mild","Severe")')
    ws["A12"] = "재식재 방식"
    put_formula(ws, "B12", '=CHOOSE(ReplantMethod,"수령 기준 자동","블록별 지정연도")')
    ws["A13"] = "TV 방식"
    put_formula(ws, "B13", '=CHOOSE(TVMethod,"영구성장","미적용")')
    ws["A14"] = "WACC"
    put_formula(ws, "B14", "=WACC")
    ws["B14"].number_format = "0.00%"
    ws["A16"] = "범례: 파란 글씨=입력값, 검정=시트 내 수식, 초록=타 시트 참조, 노란 배경=사용자 수정 셀"
    ws.column_dimensions["E"].width = 16


def build_sensitivity(wb):
    ws = wb.create_sheet("Sensitivity")
    header(ws, "Sensitivity", "EV (USD mn): CPO 판가 변동 × WACC 변동")
    ws["A3"] = "build_model.py --sensitivity 실행 시 스크립트 계산값으로 기록됨. 입력 변경 후에는 재실행 필요."


def build_index_and_memo(wb):
    ws = wb.create_sheet("Index", 0)
    header(ws, "Index", "시트 목록")
    sheets = [
        ("Dashboard", "핵심 결과 (EV·지분가치·NPV·IRR)"),
        ("Control", "시나리오 스위치, WACC, 환율, 순차입금"),
        ("Assumption", "가격·원가·Capex·수율 가정과 근거"),
        ("YieldCurve", "토양 × 수령별 FFB 수율 곡선"),
        ("Land", "블록별 면적·식재연도·토양·Inti/Plasma"),
        ("Age", "블록별 유효 수령 (재식재 반영)"),
        ("FFB", "블록별 FFB 생산량"),
        ("Calc", "생산 → 매출 → 원가 → Capex → FCFF"),
        ("DCF", "EV, 지분가치, NPV, IRR, 회수기간"),
        ("Sensitivity", "CPO 판가 × WACC 민감도"),
        ("검증메모", "모델 단순화 사항과 확인 필요 항목"),
    ]
    for i, (s, d) in enumerate(sheets):
        ws[f"A{4 + i}"], ws[f"B{4 + i}"] = s, d
    ws.column_dimensions["B"].width = 50

    m = wb.create_sheet("검증메모")
    header(m, "검증메모", "모델 단순화 사항. 변경 시 항목·원안·변경·사유·확인 필요 여부를 추가 기록")
    heads = ["구분", "항목", "현재 방식", "사유 / 한계", "확인 필요"]
    for i, h in enumerate(heads):
        c = m.cell(row=4, column=i + 1, value=h)
        c.fill, c.font = HEAD, BOLD
    memo = [
        ("단순화", "재식재", "방식 1: 기준 수령 도달 시 자동 재식재(사이클 반복). 방식 2: 블록별 지정연도",
         "면적 상한 + 이월(Houston 방식)은 Land I열에 연도를 배분해 입력", "★★"),
        ("단순화", "Mill 처리능력", "초과 물량은 점검 행에 표시만 함", "초과분 미처리·외부 판매 반영 안 됨", "★★"),
        ("단순화", "Plasma", "Plasma FFB는 전량 매입해 자체 Mill 처리", "Plasma 채권·의무비율 재배분은 미반영", "★★"),
        ("단순화", "법인세", "EBIT 양수분 × 세율", "이월결손금 미반영", "★"),
        ("단순화", "운전자본", "순매출 × 비율, 첫해 증감 0", "인수 시 기초 운전자본 별도 확인", "★"),
        ("단순화", "TV", "영구성장 시 예측기간 말 FCFF 기준, 말 시점 할인", "재식재 사이클 TV는 예측기간을 사이클 길이 이상으로 설정해 대체", "★★"),
        ("단순화", "IRR", "연말 현금흐름 기준", "EV는 Mid-year 기준으로 시점이 다름", "★"),
        ("단순화", "감가상각", "신규 Capex 정액법(연수 입력) + 기존 자산 감가상각 입력", "생물자산 회계 미반영", "★"),
    ]
    for i, row in enumerate(memo):
        for j, v in enumerate(row):
            m.cell(row=5 + i, column=j + 1, value=v)
    for col, w in zip("BCDE", (16, 55, 55, 10)):
        m.column_dimensions[col].width = w


def build(out, nblocks, n, sample):
    wb = Workbook()
    build_control(wb)
    build_assumption(wb)
    build_yieldcurve(wb)
    build_land(wb, nblocks)
    build_age(wb, nblocks, n)
    build_ffb(wb, nblocks, n)
    rownum = build_ops(wb, nblocks, n)
    build_dcf(wb, rownum, n)
    build_dashboard(wb)
    build_sensitivity(wb)
    build_index_and_memo(wb)
    if sample:
        fill_sample(wb, rownum, n)
    wb.save(out)
    print(f"생성: {out} (블록 {nblocks}행, 예측 {n}년{', 검증용 가상값' if sample else ''})")


# ---------------------------------------------------------------- 검증용 가상값

# Houston 모델 '(SU) Assumption' 시트의 업계 평균 곡선 (Class S-1~S-3, 수령 3~25)
SAMPLE_CURVE = {
    1: [9, 15, 18, 21.1, 26, 30, 31, 31, 31, 31, 31, 30, 27.9, 27.1, 26, 24.9, 24.1, 23.1, 21.9, 19.8, 18.9, 18.1, 17.1],
    2: [7.3, 13.5, 16, 18.5, 23, 25.5, 28, 28, 28, 28, 28, 27, 26, 25.5, 24.5, 23.5, 22.5, 21.5, 21, 19, 18, 17, 16],
    3: [6.2, 12, 14.5, 17, 22, 24.5, 26, 26, 26, 26, 26, 25, 24.5, 23.5, 22, 21, 20, 19, 18, 17, 16, 15, 14],
}


def fill_sample(wb, rownum, n):
    """수식 검증용 가상값. 실제 프로젝트 값이 아님."""
    c = wb["Control"]
    for ref, v in {"C5": "검증용 샘플 (가상값)", "C6": 2027, "C7": 1, "C8": 1, "C9": 1, "C10": 1,
                   "C11": 0.10, "C12": 0.02, "C13": 0.22, "C14": 16300, "C15": 1400, "C16": 20, "C17": 150}.items():
        c[ref] = v
    a = wb["Assumption"]
    scen = {6: (850, 900, 780), 7: (0.02, 0.025, 0.01), 8: (450, 480, 400), 9: (0.02, 0.025, 0.01),
            10: (160, 170, 145), 11: (0.02, 0.025, 0.01), 12: (1.0, 1.05, 0.95)}
    for r, vals in scen.items():
        for col, v in zip("CDE", vals):
            a[f"{col}{r}"] = v
        a[f"G{r}"] = "검증용 가상값"
    for col, v in zip("CDE", (1.0, 0.92, 0.80)):
        a[f"{col}{ASSUMP_CLIMATE_ROW}"] = v
    single = {18: 0.08, 19: 0.215, 20: 0.045, 21: 400000, 22: 0.4, 23: 3, 24: 25, 25: 25, 26: 0.05,
              27: 0.03, 28: 450, 29: 18, 30: 12, 31: 4, 32: 4500, 33: 700, 34: 60, 35: 20, 36: 0.08}
    for r, v in single.items():
        a[f"C{r}"] = v
    y = wb["YieldCurve"]
    for soil, col in ((1, "C"), (2, "D"), (3, "E")):
        for age in range(YC_MAXAGE + 1):
            v = SAMPLE_CURVE[soil][age - 3] if 3 <= age <= 25 else (0 if age < 3 else None)
            y[f"{col}{YC_ROW0 + age}"] = v
    y["F5"] = "샘플: Houston 모델 업계 평균 곡선(Class S-1~S-3). 수령 26 이후는 감소율 적용"
    land = wb["Land"]
    blocks = [("Estate A", "A01", "Inti", 1, 2005, 1200, 1.0, None),
              ("Estate A", "A02", "Inti", 2, 2010, 900, 0.95, 2032),
              ("Estate B", "B01", "Inti", 1, 2016, 1500, 0.9, None),
              ("Estate B", "B02", "Inti", 3, 2020, 600, 1.0, None),
              ("Estate C", "C01", "Inti", 2, 2028, 800, 1.0, None),
              ("Plasma", "P01", "Plasma", 2, 2012, 700, 1.0, None)]
    for i, b in enumerate(blocks):
        r = LAND_ROW0 + i
        for col, v in zip("BCDEFGHI", b):
            land[f"{col}{r}"] = v
        land[f"J{r}"] = "검증용 가상값"
    calc = wb["Calc"]
    for t in range(1, n + 1):
        col = ycol(t)
        calc[f"{col}{rownum['ext_ffb']}"] = 30000
        calc[f"{col}{rownum['x_mill']}"] = 5 if t == 2 else 0
        calc[f"{col}{rownum['da_exist']}"] = 3 if t <= 10 else 0


# ---------------------------------------------------------------- 독립 계산 엔진

def read_inputs(path):
    wb = load_workbook(path, data_only=True)
    names = {}
    for name, dn in wb.defined_names.items():
        sheet, ref = dn.attr_text.split("!")
        names[name] = wb[sheet][ref.replace("$", "")].value
    land = wb["Land"]
    blocks = []
    r = LAND_ROW0
    while land[f"A{r}"].value is not None:
        g = land[f"G{r}"].value
        if g not in (None, ""):
            blocks.append(dict(type=land[f"D{r}"].value, soil=land[f"E{r}"].value, py=land[f"F{r}"].value,
                               area=g, adj=land[f"H{r}"].value or 1, ry=land[f"I{r}"].value))
        r += 1
    y = wb["YieldCurve"]
    curve = {s: [y[f"{col}{YC_ROW0 + a}"].value or 0 for a in range(YC_MAXAGE + 1)]
             for s, col in ((1, "C"), (2, "D"), (3, "E"))}
    calc = wb["Calc"]
    n, rownum = 0, {}
    while calc[f"{ycol(n + 1)}5"].value is not None:
        n += 1
    for row in range(1, calc.max_row + 1):
        rownum[calc[f"A{row}"].value] = row
    rowvals = lambda label: [calc[f"{ycol(t)}{rownum[label]}"].value or 0 for t in range(1, n + 1)]
    return wb, names, blocks, curve, n, dict(ext=rowvals("외부매입 FFB"), xmill=rowvals("Mill·인프라 Capex"),
                                            daex=rowvals("기존 자산 감가상각"))


def engine(names, blocks, curve, n, rows, cpo_mult=1.0, wacc=None):
    N = names
    s = N["Scenario"]
    wb_vals = N["_scen"]
    sel = {k: v[s - 1] for k, v in wb_vals.items()}
    climf = N["_clim"][N["Climate"] - 1]
    wacc = N["WACC"] if wacc is None else wacc
    res = dict(fcff=[], pv=[])
    cum = []
    prev_nwc = None
    for t in range(1, n + 1):
        yr = N["StartYear"] + t - 1
        inti = plasma = mat = imm = plant = 0.0
        for b in blocks:
            if yr < b["py"]:
                age = -1
            elif N["ReplantMethod"] == 1:
                age = (yr - b["py"]) % N["Cutoff"]
            elif b["ry"] and yr >= b["ry"]:
                age = yr - b["ry"]
            else:
                age = yr - b["py"]
            if age < 0:
                continue
            cv = curve[b["soil"]]
            yv = cv[min(age, YC_MAXAGE)] if age <= N["DeclAge"] else cv[N["DeclAge"]] * (1 - N["DeclRate"]) ** (age - N["DeclAge"])
            ffb = b["area"] * b["adj"] * (N["PlasmaW"] if b["type"] == "Plasma" else 1) * climf * sel["YieldF"] * yv
            if b["type"] == "Inti":
                inti += ffb
                mat += b["area"] if age >= N["MatAge"] else 0
                imm += b["area"] if 1 <= age < N["MatAge"] else 0
                plant += b["area"] if age == 0 else 0
            elif b["type"] == "Plasma":
                plasma += ffb
        ext = rows["ext"][t - 1]
        tot = inti + plasma + ext
        idx = (1 + N["Infl"]) ** (t - 1)
        cpo_p = sel["CPO_P0"] * cpo_mult * (1 + sel["CPO_G"]) ** (t - 1)
        pk_p = sel["PK_P0"] * (1 + sel["PK_G"]) ** (t - 1)
        ffb_p = sel["FFB_P0"] * (1 + sel["FFB_G"]) ** (t - 1)
        gross = tot * N["OER"] * cpo_p + tot * N["KER"] * pk_p
        rev = gross * (1 - N["Deduct"])
        opex = (mat * N["C_Field"] * idx + inti * N["C_Harvest"] * idx + (plasma + ext) * ffb_p
                + tot * N["C_Mill"] * idx + N["C_GA"] * 1e6 * idx)
        ebitda = rev - opex
        capex = (plant * N["X_Dev"] + imm * N["X_Immat"] + mat * N["X_Maint"]) * idx + rows["xmill"][t - 1] * 1e6
        cum.append((cum[-1] if cum else 0) + capex)
        da = (cum[-1] - (cum[t - 1 - N["DepYears"]] if t > N["DepYears"] else 0)) / N["DepYears"] + rows["daex"][t - 1] * 1e6
        ebit = ebitda - da
        tax = max(0, ebit) * N["TaxRate"]
        nwc = rev * N["NWCPct"]
        dnwc = 0 if prev_nwc is None else nwc - prev_nwc
        prev_nwc = nwc
        fcff = ebit - tax + da - capex - dnwc
        res["fcff"].append(fcff)
        res["pv"].append(fcff / (1 + wacc) ** (t - 0.5))
    tv = res["fcff"][-1] * (1 + N["TG"]) / (wacc - N["TG"]) / 1e6 if N["TVMethod"] == 1 else 0
    ev = sum(res["pv"]) / 1e6 + tv / (1 + wacc) ** n
    return dict(EV=ev, Equity=ev - N["NetDebt"], TV=tv, FCFF1=res["fcff"][0] / 1e6)


def load_engine_inputs(path):
    wb, names, blocks, curve, n, rows = read_inputs(path)
    a = wb["Assumption"]
    names["_scen"] = {name: [a[f"{c}{row}"].value for c in "CDE"] for row, name, _, _ in ASSUMP_SCEN}
    names["_clim"] = [a[f"{c}{ASSUMP_CLIMATE_ROW}"].value for c in "CDE"]
    return wb, names, blocks, curve, n, rows


def check(path, recalc):
    _, names, blocks, curve, n, rows = load_engine_inputs(path)
    r = engine(names, blocks, curve, n, rows)
    print("독립 계산(엔진):", {k: round(v, 3) for k, v in r.items()})
    if recalc:
        wb = load_workbook(recalc, data_only=True)
        d = wb["DCF"]
        xl = dict(EV=d["C8"].value, Equity=d["C9"].value, TV=d["C6"].value)
        print("엑셀 수식(재계산본):", xl)
        ok = all(isinstance(xl[k], (int, float)) and abs(xl[k] - r[k]) <= max(1e-6, abs(r[k]) * 1e-7) for k in xl)
        print("대조 결과:", "일치 (MATCH)" if ok else "불일치 (MISMATCH)")
        return 0 if ok else 1
    return 0


def sensitivity(path):
    wb, names, blocks, curve, n, rows = load_engine_inputs(path)
    ws = load_workbook(path)
    s = ws["Sensitivity"]
    mults = [0.8, 0.9, 1.0, 1.1, 1.2]
    waccs = [names["WACC"] + d for d in (-0.02, -0.01, 0, 0.01, 0.02)]
    s["A5"] = "CPO 판가 \\ WACC"
    for j, w in enumerate(waccs):
        s.cell(row=5, column=2 + j, value=w).number_format = "0.0%"
    for i, m in enumerate(mults):
        s.cell(row=6 + i, column=1, value=f"{m - 1:+.0%}")
        for j, w in enumerate(waccs):
            s.cell(row=6 + i, column=2 + j, value=round(engine(names, blocks, curve, n, rows, m, w)["EV"], 1))
    s["A12"] = "스크립트 계산값(하드코딩). 입력 변경 후 --sensitivity 재실행 필요."
    ws.save(path)
    print(f"민감도 표 기록: {path}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out")
    ap.add_argument("--sample", action="store_true")
    ap.add_argument("--blocks", type=int, default=40)
    ap.add_argument("--years", type=int, default=30)
    ap.add_argument("--check")
    ap.add_argument("--recalc")
    ap.add_argument("--sensitivity")
    a = ap.parse_args()
    if a.out:
        build(a.out, a.blocks, a.years, a.sample)
    elif a.check:
        sys.exit(check(a.check, a.recalc))
    elif a.sensitivity:
        sensitivity(a.sensitivity)
    else:
        ap.print_help()
