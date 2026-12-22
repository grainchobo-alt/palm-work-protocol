---
name: mmr-review
description: 인니 현지 MMR(Monthly Management Report) 분과별 한글본·종합 Summary 작성, 과거 MMR 대비 변동·리스크 점검, 분과별 월간 누적 관리(KPI 추이·이슈 이력·변경 로그). 월간 MMR 요약, 분과별 변경 추적, 연속성 비교 요청 시 사용.
---

# mmr-review

호출 예: `/mmr-review 2026-10`

- 실행 파이썬: 프로젝트 `.venv` (`.venv/Scripts/python.exe`, 이하 `py`). 스크립트 위치: `.claude/skills/mmr-review/scripts/`
- 분과명은 `depts.py`의 표준 분과명으로 자동 통일함(R&D·RnD·Research and Development → R&D, OMS·Estate → Operational Estate 등). 새 표기가 나오면 ALIASES에 추가함.

## 월간 루틴
1. **원본 확인·복사**: 현지 수령 파일을 `data/mmr/raw/<YYYY-MM>/`에 복사함. 없으면 사용자에게 위치를 요청함.
2. **DB 등록**: `py mmr.py ingest data/mmr/raw/<YYYY-MM> --month <YYYY-MM> --kind 원본`
3. **원본 준비**: 파일별 텍스트·쪽 이미지를 추출함(pymupdf). 텍스트가 거의 없는 쪽(차트·표 이미지)을 목록으로 만듦.
4. **분과별 한글본 (병렬)**: `mmr-dept-summarizer` 에이전트를 분과별로 호출함(큰 파일은 단독, 작은 파일은 2~4건 묶음).
   - 산출: summary.md, kpi.json, issues.json. 양식은 [양식.md](양식.md)
   - 에이전트는 전월 KPI 이름·issue_key를 `mmr.py kpi-show`로 확인해 맞춤
5. **KPI·이슈 등록**: entity에 `[표준 분과명]` 접두어가 있는지 확인하고 `mmr.py kpi-add` / `issue-add`로 등록함.
6. **리스크 판정**: `py mmr.py risk --month <YYYY-MM>`
   - 기준 3·4는 전월까지 같은 지표명·이슈 키가 쌓여 있어야 판정됨
7. **종합 Summary**: 분과별 요약 장과 리스크 결과로 종합본을 작성함(요약 → 의사결정 필요 사항 → 분과별 핵심 → 주제별 → 리스크 → 부서 간 수치 대조 → 종합). 부서 간 같은 지표의 수치를 대조해 불일치를 표기함.
8. **Word 변환·쪽수 확인**
   - `py md2docx.py <md> <docx>` (A4, 맑은 고딕 9.5pt, 표 머리 반복, 쪽 번호)
   - `powershell -File pages.ps1 -Files <docx 목록>` (Word로 쪽수 계산·PDF 출력). 목표 10쪽 내외
9. **저장·누적**
   - `outputs/mmr/<YYYY-MM>/MMR_<YYYY-MM>_NN_<분과>.docx/.md`, `MMR_<YYYY-MM>_00_종합_Summary.docx`
   - 한글본 md를 `data/mmr/ko/<YYYY-MM>/`에 복사 → `py mmr.py ingest data/mmr/ko/<YYYY-MM> --month <YYYY-MM> --kind 한글요약`
   - `py mmr.py summary-add --month <YYYY-MM> --dept <분과|전사> --file <md>`
10. **변경 로그·누적 리포트**
   - 전월 대비 변경 사항을 changes.json으로 작성해 `py mmr_track.py change-add --file changes.json`
   - `py mmr_track.py report --to <YYYY-MM>` → `outputs/mmr/track/MMR_누적관리_<기간>.xlsx/.html`
11. **검색 색인 갱신**: `py .claude/skills/mmr-rag/scripts/rag.py build` (mmr-rag Skill)

## 누적 관리 (mmr_track.py)
| 명령 | 용도 |
|---|---|
| `load <폴더>` | `mmr-dept-tracker` 산출물(kpi_*.json, issues_*.json, *_aligned.json, changes.json, history.md) 일괄 적재 |
| `change-add --file` | 변경 로그 추가 |
| `report --to <YYYY-MM> [--from]` | 엑셀(Index, 분과요약, KPI추이, 이슈이력, 변경로그, 리스크추이) + 오프라인 HTML 대시보드 |
| `dept "<분과>" --to` | 분과 한 곳의 지표 추이·이슈 이력·변경 로그를 표로 출력 |

- 과거 여러 달을 한꺼번에 정렬할 때는 `mmr-dept-tracker` 에이전트를 분과별로 호출함.

## 리스크 감지 기준 (mmr.py 상단 상수)
| No. | 기준 | 조건 |
|---|---|---|
| 1 | 당월 계획 대비 | 달성률 ±10%p 이상 |
| 2 | 연 누계 계획 대비 | 달성률 ±10%p 이상 |
| 3 | 추세 | 동일 지표 3개월 연속 전월 대비 악화 (4개월 데이터 필요) |
| 4 | 이슈 지속 | 동일 이슈 2개월 이상 미해결 |

- 비교 대상 월이 없으면 "비교 불가(데이터 부족)"로 표기함.

## 참고
- 키워드 검색: `mmr.py search` (SQLite trigram). 의미 검색·교차 언어 검색은 mmr-rag Skill
- 민감도 레이블로 암호화된 Office 파일(DRMEncryptedDataSpace)은 추출되지 않음. 우회하지 않고 사용자에게 해제본을 요청함
- `data/`, `outputs/`, `.venv/`는 Git에 올리지 않음 (.gitignore)
