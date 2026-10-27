---
name: mmr-review
description: 인니 현지 MMR(Monthly Management Report) 한국어 요약과 과거 MMR 대비 변동·리스크 점검. 월간 MMR 파일 요약, 과거 MMR 검색, 연속성 비교 요청 시 사용.
---

# mmr-review

호출 예: `/mmr-review 2026-08`

## 절차
1. **원본 확인**: `data/mmr/raw/<YYYY-MM>/`에 해당 월 MMR 파일이 있는지 확인함. 없으면 사용자에게 위치를 요청함.
2. **DB 등록**: `python .claude/skills/mmr-review/scripts/mmr.py ingest data/mmr/raw/<YYYY-MM> --month <YYYY-MM>`
3. **부서별 요약**: 원본을 읽고 [양식.md](양식.md)에 따라 한국어 요약을 작성함. 인니어 요약 기준은 `docs/업무정의서.md` 1.9를 따름.
4. **과거 맥락 검색**: 요약 중 주요 이슈·지표마다 과거 MMR을 검색해 연속성을 확인함.
   - `mmr.py search "<키워드>" --to <전월>`
   - `mmr.py summary-show --month <전월>`
   - 검색 결과를 인용할 때는 [월 | 파일 | 위치]를 함께 표기함.
5. **KPI·이슈 기록**: 요약에서 추출한 수치와 이슈를 JSON으로 작성해 등록함.
   - `mmr.py kpi-add --file kpi.json`
     - basis: "월"(당월 계획 대비) 또는 "누계"(연 누계 계획 대비)
     - 원가처럼 낮을수록 좋은 지표는 `higher_is_better: 0`
   - `mmr.py issue-add --file issues.json`
     - 같은 이슈는 매월 같은 `issue_key`를 사용함
     - status: 미해결 / 진행 / 해결
6. **리스크 판정**: `mmr.py risk --month <YYYY-MM>` 결과를 요약본 "리스크 감지" 장에 반영함.
7. **저장**
   - 결과물: `outputs/mmr/<YYYY-MM>/MMR_요약_<YYYY-MM>.md`. docx는 요청 시 작성함.
   - DB 등록: `mmr.py summary-add --month <YYYY-MM> --dept 전사 --file <요약 파일>`

## 리스크 감지 기준 (mmr.py 상단 상수)
| No. | 기준 | 조건 |
|---|---|---|
| 1 | 당월 계획 대비 | 달성률 ±10%p 이상 |
| 2 | 연 누계 계획 대비 | 달성률 ±10%p 이상 |
| 3 | 추세 | 동일 지표 3개월 연속 전월 대비 악화 (4개월 데이터 필요) |
| 4 | 이슈 지속 | 동일 이슈 2개월 이상 미해결 |

- 비교 대상 월이 없으면 "비교 불가(데이터 부족)"로 표기함.

## 참고
- 검색은 SQLite trigram 색인을 사용함. 3글자 이상 검색어는 색인 검색, 2글자 이하는 부분 일치 검색임.
- PDF 원본은 `pip install pypdf` 설치 후 등록 가능함.
- `data/`와 `outputs/`는 사내 자료이므로 Git에 올리지 않음 (.gitignore).
