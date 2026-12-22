---
name: mmr-rag
description: 과거 MMR(원본·한글 요약본) 전체에서 특정 정보를 찾는 검색(RAG). "언제부터 ~가 문제였나", "~ 관련 원문 찾아줘", 월·분과를 넘나드는 질문, 검색 성능 평가 요청 시 사용.
---

# mmr-rag

- 모든 처리는 PC 안에서만 함. 임베딩 모델(`intfloat/multilingual-e5-small`)은 최초 1회 내려받은 로컬 캐시로 실행함.
- 실행 파이썬: 프로젝트 `.venv` (`.venv/Scripts/python.exe`). 설치: `python -m venv .venv` → `pip install -r requirements.txt` (torch는 CPU판 `--index-url https://download.pytorch.org/whl/cpu`)

## 구조
| 단계 | 방식 |
|---|---|
| 원천 | `data/mmr/mmr.db`의 documents·chunks (mmr-review `ingest`로 등록한 원본 PDF·한글 요약본) |
| 청킹 | 쪽(PDF)·문단(docx) 단위 → 줄 경계로 900자 이하, 150자 겹침, 40자 미만 제거. 메타데이터: 월·분과·종류·파일·쪽 |
| 임베딩 | multilingual-e5-small(384차원). 청크 앞에 `[월 | 분과 | 종류 | 파일 | 쪽]` 머리글을 붙여 임베딩. 질의 "query: ", 문서 "passage: " 접두어 |
| 키워드 | BM25 (한글 글자 2-gram + 영문·숫자 단어) |
| 결합 | Reciprocal Rank Fusion (k=60, 각 방식 상위 200 후보) |
| smart 모드 (기본) | 질의 이해(월 추론 → 월 필터, 분과 추론 → 순위 가산, 한→영·인니 용어 확장) + 한글 요약 청크로 (월, 분과) 범위 좁히기 + 가중 RRF(BM25 0.3). 원본 청크(쪽 근거)를 반환하고 한글 요약 청크를 함께 보여줌. '최근·이번 달·현재'는 최신 월로 해석 |
| 이름 사전 | `data/mmr/aliases.json`(한글 법인·농장·공장·지역명 96항목 ↔ 영문·인니어 표기, 띄어쓰기 무시). 새 한글 표기를 쓰면 ko 목록에 추가(Git 제외 폴더) |
| 저장 | `data/mmr/rag/` chunks.jsonl, emb.npy, cache.npz(본문 해시별 임베딩, 증분 갱신), meta.json |

## 명령
```
.venv/Scripts/python.exe .claude/skills/mmr-rag/scripts/rag.py build              # 신규·변경 청크만 임베딩
.venv/Scripts/python.exe .claude/skills/mmr-rag/scripts/rag.py search "질문" [-k 8] [--summary 2] [--month 2026-09] [--dept Commercial] [--kind 원본|한글요약] [--mode smart|hybrid|dense|bm25]
.venv/Scripts/python.exe .claude/skills/mmr-rag/scripts/rag.py eval <eval.jsonl> --out outputs/mmr/rag/평가_<YYYY-MM-DD>.md
.venv/Scripts/python.exe .claude/skills/mmr-rag/scripts/rag.py stats
```

## 답변 절차
1. `search`로 상위 청크를 찾고, 근거가 부족하면 월·분과 필터나 다른 표현으로 재검색함(최대 3회).
2. 답변의 모든 수치·사실 뒤에 [월 | 파일 | 쪽]을 붙임. 검색 결과에 없는 내용은 "확인 안 됨"으로 씀.
3. 한글 요약본과 원본 수치가 다르면 원본을 우선하고 차이를 표기함.

## 평가 (2026-11-11, 질문 60개, 원본 쪽 기준)
- smart: Hit@1 38.3% · Hit@5 65.0% · MRR@10 0.501 (기준선 hybrid·원본만 Hit@5 18.3% · MRR 0.114). 상세: `outputs/mmr/rag/MMR_RAG_평가_2026-11-11.md`
- 약점: 정답 쪽 텍스트에 이름이 없는 경우, 표 속 수치, 두 달 비교, 정의·표지 질문. 해당 질문은 한글 요약 청크와 원본을 직접 확인함
- 한계: 규칙·가중치를 같은 60문항으로 조정해 낙관적임(표준오차 약 ±6%p). 새 달 질문은 검증 세트로 분리해 점검
- 호출당 약 20초(모델 로드·BM25 구성). 여러 질문은 한 번에 묶어 실행

- 평가 세트(jsonl): {id, q, month, dept, type, gold:[{file, page}], answer, has_hint}
- 지표: Hit@1/3/5/10, MRR@10, nDCG@10, Recall@10(정답 쪽 기준), 월·분과 적중@5. 방식별(bm25/dense/hybrid/hybrid·원본만)과 유형·월·단서 유무별 비교
- 매월 새 MMR 등록 후 `build` → 평가 세트에 그 달 질문 5~10개 추가 → `eval`로 성능 추적
