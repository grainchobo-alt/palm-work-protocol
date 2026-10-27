---
name: ffb-seasonality
description: FFB 생산성 분석. 월별 계절지수(Seasonality), 반기 비중, 센서스 정확도(VAR%), Census vs R&D, Rolling 연간 전망, 계획 대비 점검 요청 시 사용.
---

# ffb-seasonality

- 방법은 `docs/업무정의서.md` 1.3을 따름: 계량 모형 없이 과거 3~5개년 월별 실적 패턴 기반으로 보정하며, 예산 → 센서스 → 월별 실적 순으로 전망을 계속 수정함.

## 절차
1. **입력 준비**: 표준 입력 양식에 원천 자료를 옮김.
   - 양식 생성: `python .claude/skills/ffb-seasonality/scripts/build_input_template.py --out data/ffb/ffb_input.xlsx`
   - 시트: 월별실적, 센서스, 전망이력
   - 원천 자료 예: `2026_PT_PAR_CENSUS_결과.xlsx`, `PRODUKSI 2023-2025 SENSUS.xlsx`
2. **분석 실행**
   ```
   python .claude/skills/ffb-seasonality/scripts/seasonality.py data/ffb/ffb_input.xlsx --base-year 2026 --out-dir outputs/ffb-seasonality/<YYYY-MM>
       [--level region|entity] [--years 3] [--type Inti|all] [--census-col RnD|Census] [--no-adjust] [--exclude-years 2024]
   ```
   - `--level`: region(지역 기본) / entity(지역/법인)
   - `--years`: 과거 기준 연수 (3~5)
   - `--type`: 기본 Inti. 칼리만탄 Independent 미집계 시 Inti로 통일함
   - `--census-col`: 전망에 쓸 센서스 (기본 R&D)
   - `--no-adjust`: 과거 VAR% 평균 보정을 적용하지 않음
   - `--exclude-years`: 반기 비중 평균에서 특이 연도 제외 (예: 가뭄 연도)
3. **결과 확인**: `FFB_분석_<기준연도>_<단위>.xlsx`(시트 7개)와 `.md` 요약을 확인함.
   - 시트: 점검, 계절지수, 반기비중, 센서스정확도, Census_vs_RnD, 전망, 계획대비
4. **데이터 점검 결과 우선 처리**
   - 점검 항목: 복사 오류 의심(연도 간 12개월 값 동일), 누락 월, 이상치 의심(동월 평균 대비 ±40%)
   - 점검 결과가 있으면 원천 확인 후 정정하고, 정정 내역과 영향을 보고서 Ⅰ장에 기재함.
5. **전망 갱신 기록**: 이번 연간 전망을 입력 양식의 전망이력 시트에 추가함. 다음 실행 시 이전 대비 변경 폭이 산출됨.
6. **보고서 작성**
   - [보고서양식.md](보고서양식.md) 구조로 작성함. 기본은 md 요약임.
   - docx 보고서는 요청 시 docx Skill로 작성함.

## 계산 기준
| 항목 | 기준 |
|---|---|
| 계절지수 | 연도별 (월 실적 ÷ 연간 월평균 × 100)의 과거 연수 평균. 115 이상 적색, 85 이하 청색 |
| 반기 비중 | 하반기 ÷ 연간. 과거 평균과 특이 연도 제외 평균 병기 |
| VAR% | (실적 − 센서스) ÷ 센서스. 단위·반기별 과거 평균 |
| 연간 전망 | 실적 월은 실적. 잔여 반기는 센서스 × (1 + 해당 단위·반기 평균 VAR%)를 계절지수 비율로 월별 배분 |
| 합계 전망 | 단위별 전망의 합산 (전사 단일 오차율 미적용) |
| 계획 대비 | 계획의 하반기 비중 vs 과거 실적 하반기 비중, 실적 반영월 달성률 |

## 검증 (2026-10-27)
- 센서스 보고서 수치(반기 실적·센서스)를 시험 입력으로 넣어 대조함.
- 반기 비중, 특이 연도 제외 평균, VAR%, Census vs R&D, 연간 전망, 예산 대비 차이가 보고서와 일치함.
- 계절지수는 원천 월별 자료가 없어 표 수준 대조를 하지 못함. 원천 자료 확보 시 재검증 필요함.
