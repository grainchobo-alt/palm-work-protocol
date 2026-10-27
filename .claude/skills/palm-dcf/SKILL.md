---
name: palm-dcf
description: 인도네시아 팜 농장 신규 투자·인수 DCF 검토. 재식재 계획, Inti·Plasma, Mill OER·KER, FFB Yield Curve를 반영한 가치평가 모델 작성·검토 요청 시 사용.
---

# palm-dcf

1. [방법론.md](방법론.md)를 먼저 읽고, 모듈 구조와 선택 기준에 따라 검토 대상에 맞는 방식을 정함.
2. 작성 기준은 `docs/업무정의서.md` 1.6.2(신규 농장 투자·인수 DCF), 2장(데이터·수치), 3.2(엑셀 모델 규칙)를 따름.
3. 방법론.md의 참고값은 기본값으로 쓰지 않음. 프로젝트별 실사 자료로 입력하고, 없으면 "확인 필요"로 표기함.

## 엑셀 양식 생성 (scripts/build_model.py)

```
python build_model.py --out outputs/palm-dcf/<프로젝트>.xlsx [--blocks 40] [--years 30]
python build_model.py --out 샘플.xlsx --sample      # 검증용 가상값 포함
python build_model.py --sensitivity <파일>.xlsx      # CPO 판가 × WACC 민감도 표 기록
python build_model.py --check <파일>.xlsx --recalc <재계산본>.xlsx   # 수식 결과 대조
```

- 시트: Index, Dashboard, Control, Assumption, YieldCurve, Land, Age, FFB, Calc, DCF, Sensitivity, 검증메모.
- 입력은 노란 셀(Control·Assumption·YieldCurve·Land, Calc의 외부매입 FFB·Mill Capex·기존 감가상각 행)만 수정함.
- 재계산 검증: `soffice --headless --calc --convert-to xlsx --outdir <폴더> <파일>.xlsx`로 재계산본을 만든 뒤 `--check`로 대조함.
- 단순화 사항(재식재 면적 상한, Mill 처리능력 초과분, Plasma 채권 등)은 양식의 검증메모 시트에 기재되어 있음. 해당 항목이 중요한 검토에서는 양식을 수정하고 검증메모에 기록함.
