# Skill 목록

- 위치: `.claude/skills/<Skill명>/`
- 호출 방법: `/<Skill명>`으로 직접 호출하거나, 요청 내용이 Skill 설명과 맞으면 Claude가 자동 적용함.
- 각 Skill은 독립적임. 단, mmr-review와 mmr-rag는 같은 DB(`data/mmr/mmr.db`)를 공유함.
- 에이전트 정의: `.claude/agents/` (mmr-dept-summarizer, mmr-dept-tracker)
- 파이썬: 프로젝트 `.venv` (`requirements.txt`)
- 작성 기준은 `CLAUDE.md`와 `docs/업무정의서.md`를 공통으로 따름.

## 요약

| Skill | 용도 | 호출 예 | 업무정의서 |
|---|---|---|---|
| palm-dcf | 팜 농장 신규 투자·인수 DCF 검토, 엑셀 DCF 양식 생성 | "신규 농장 DCF 양식 만들어줘", `/palm-dcf` | 1.6.2 |
| peer-analysis | 경쟁사(IDX 6개사) 생산성·재무 비교 보고서 | "2Q26 경쟁사 분석 작성", `/peer-analysis` | 1.5 |
| mmr-review | 현지 MMR 분과별 한글본·종합 Summary, 리스크 판정, 분과별 누적 관리 | `/mmr-review 2026-10` | 1.1, 1.9 |
| mmr-rag | 과거 MMR 전체 의미 검색(한↔영·인니 교차), 검색 성능 평가 | "7월부터 FFA 문제 원문 찾아줘", `/mmr-rag` | 1.9 |
| ffb-seasonality | FFB 계절지수·반기 비중·센서스 정확도·Rolling 전망 | "8월 기준 FFB 전망 갱신", `/ffb-seasonality` | 1.3 |

## 1. palm-dcf

| 항목 | 내용 |
|---|---|
| 구성 | SKILL.md, 방법론.md(Palma·Houston 모델 로직 비교, 선택 기준), scripts/build_model.py |
| 명령 | `build_model.py --out <파일>.xlsx` (빈 양식), `--sample` (검증용 가상값), `--sensitivity <파일>` (CPO 판가 × WACC 민감도), `--check <파일> --recalc <재계산본>` (수식 대조) |
| 양식 시트 | Index, Dashboard, Control, Assumption, YieldCurve, Land, Age, FFB, Calc, DCF, Sensitivity, 검증메모 |
| 주요 기능 | 토양 × 수령 Yield Curve, 재식재(수령 기준 자동 / 블록별 지정연도), Inti·Plasma·외부매입, OER·KER, Mid-year 할인, TV(영구성장 / 미적용), EV → 지분가치, NPV·IRR·회수기간 |
| 산출물 | `outputs/palm-dcf/` |
| 검증 | 엑셀 수식 결과(LibreOffice 재계산)와 Python 독립 계산 대조. 스위치 조합 4종 일치 |
| 한계 | 재식재 면적 상한 + 이월은 지정연도 입력으로 대체. Mill 처리능력 초과분은 표시만 함. Plasma 채권 미반영. 이월결손금 미반영 |

## 2. peer-analysis

| 항목 | 내용 |
|---|---|
| 구성 | SKILL.md, 템플릿.md(Ⅰ~Ⅷ장 + 별첨), scripts/build_data_template.py |
| 명령 | `build_data_template.py --out <파일>.xlsx [--quarters 1Q25,...,2Q26]` |
| 보고서 구조 | 요약 → 업계 대비 위치 → 분기 Breakdown → OER·KER·Yield 추이 → FFB 조달 구조 → 재무지표(신규) → 투자·사업구조 동향 → 종합 → 별첨 |
| 데이터 양식 | 생산지표, 재무지표(비율 자동 계산: EBITDA 마진, 영업이익률, 순이익률, 순차입금/EBITDA, ROE, Capex/매출), 회사개요, 정의·출처 |
| 산출물 | `outputs/peer-analysis/` |
| 검증 | 재무비율 수식 6개 계산값 확인 |
| 한계 | 재무지표 항목은 제안안 기준. 공시 수치는 작성 시 검색으로 수집 |

## 3. mmr-review

| 항목 | 내용 |
|---|---|
| 구성 | SKILL.md, 양식.md, scripts/mmr.py · depts.py · mmr_track.py · md2docx.py · pages.ps1 |
| 명령 | `mmr.py ingest(--kind 원본/한글요약) / normalize / docs / search / summary-add / summary-show / kpi-add / kpi-show / issue-add / risk`, `mmr_track.py load / change-add / report / dept` |
| 절차 | 원본 등록 → 분과별 한글본(에이전트 병렬) → KPI·이슈 등록 → 리스크 판정 → 종합 Summary → Word 변환 → 변경 로그·누적 리포트 → 검색 색인 갱신 |
| 리스크 기준 | ① 당월 계획 대비 ±10%p ② 연 누계 계획 대비 ±10%p ③ 3개월 연속 전월 대비 악화 ④ 동일 이슈 2개월 이상 미해결 |
| 누적 관리 | 분과 × 월 × 지표: KPI 추이, 이슈 이력(첫 등장·연속 미해결), 변경 로그(신규·악화·개선·해결·지속·계획변경), 리스크 추이 → xlsx + 오프라인 HTML |
| 데이터 | `data/mmr/raw/<YYYY-MM>/` 원본, `data/mmr/ko/<YYYY-MM>/` 한글 요약본, `data/mmr/mmr.db` (Git 제외) |
| 산출물 | `outputs/mmr/<YYYY-MM>/`, `outputs/mmr/track/` |
| 검증 | 2026-09 원본 11건 → 한글본 11건(7~12쪽)·종합 8쪽, KPI 276·이슈 164 등록, 리스크 주의 117건 판정. 5~9월 문서 113건 등록 |
| 한계 | 암호화(민감도 레이블) Office 파일은 추출 불가. 8월 MCR·6월 R&D·Seed 원본 미수령 |

## 3-1. mmr-rag

| 항목 | 내용 |
|---|---|
| 구성 | SKILL.md, scripts/rag.py |
| 명령 | `rag.py build / search / eval / stats` |
| 방식 | 900자 청크(150자 겹침) + multilingual-e5-small 로컬 임베딩 + BM25(한글 2-gram) → RRF 결합. smart 모드: 월·분과 추론, 한→영·인니 용어 확장, 한글 이름 사전(aliases.json), 한글 요약 경유 범위 좁히기 |
| 데이터 | `data/mmr/rag/` (Git 제외) |
| 검증 | 평가 질문 60개 기준 smart Hit@5 65.0% · MRR 0.501(기준선 Hit@5 18.3%). 보고서: `outputs/mmr/rag/MMR_RAG_평가_2026-11-11.md` |
| 한계 | 정답 쪽 텍스트에 이름이 없는 질문·표 속 수치 질문에 약함. 이름 사전의 한글 표기는 작성자 추정. 답변 생성 LLM은 Claude Code가 담당(로컬 LLM 미설치). 이미지로만 된 쪽은 색인되지 않음. 호출당 약 20초 |

## 4. ffb-seasonality

| 항목 | 내용 |
|---|---|
| 구성 | SKILL.md, 보고서양식.md(Executive Summary ~ Ⅸ장 + 별첨), scripts/build_input_template.py, scripts/seasonality.py |
| 명령 | `build_input_template.py --out <파일>.xlsx`, `seasonality.py <입력> --base-year <연도> --out-dir <폴더> [--level region\|entity] [--years 3] [--census-col RnD\|Census] [--no-adjust] [--exclude-years ...]` |
| 분석 | 데이터 점검(복사 오류·누락·이상치), 계절지수, 반기 비중, VAR%, Census vs R&D, Rolling 연간 전망(지역별 오차 보정, 합계는 단위별 합산), 계획 대비 점검, 이전 전망 대비 변경 |
| 산출물 | `outputs/ffb-seasonality/<YYYY-MM>/` 결과 xlsx(시트 7개) + 요약 md. docx는 요청 시 |
| 검증 | 센서스 보고서의 반기 비중, VAR%, Census vs R&D, 연간 전망, 예산 대비 차이와 일치 |
| 한계 | 계절지수는 원천 월별 자료 확보 후 재검증 필요 |

## Skill 수정·추가
- 수정: 해당 Skill 폴더의 SKILL.md(절차), 양식·방법론 문서, 스크립트를 수정함. 수정 후 검증 결과를 이 문서에 갱신함.
- 추가: `.claude/skills/<새 Skill명>/SKILL.md`를 만들고 이 문서 요약 표에 추가함.
- 동기화: `git add -A; git commit; git push` 후 다른 PC에서 `git pull`
