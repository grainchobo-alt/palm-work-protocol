# 업무 Protocol

팜사업운영그룹 업무용 Claude Code 프로젝트. 지침·업무정의서·PRD와 업무별 Skill 5종, 서브에이전트 정의 2종을 담고 있음. Skill 상세는 `docs/Skill목록.md` 참조.

## 구성

| 경로 | 내용 |
|---|---|
| `CLAUDE.md` | 프로젝트 지침 (업무 배경, 문체, 구성, 작업 원칙) |
| `docs/업무정의서.md` | 업무 유형별 작성 기준 (CLAUDE.md에서 자동 로드) |
| `docs/PRD.md` | 업무 지원 시스템 요구사항 |
| `.claude/skills/palm-dcf/` | 팜 농장 투자·인수 DCF: 방법론.md, 엑셀 양식 생성 스크립트 |
| `.claude/skills/peer-analysis/` | 경쟁사 분석: 보고서 템플릿, 데이터 입력 양식 생성 스크립트 |
| `.claude/skills/mmr-review/` | MMR 한국어 요약: 양식, DB·검색·리스크 판정, 분과별 누적 관리(mmr_track.py), Word 변환 스크립트 |
| `.claude/skills/mmr-rag/` | MMR 의미 검색(청킹·임베딩·BM25 하이브리드)과 검색 성능 평가 |
| `.claude/agents/` | 서브에이전트 정의: mmr-dept-summarizer(분과 한글본), mmr-dept-tracker(5~9월 정렬·변경 이력) |
| `docs/MMR_Architecture.html` | 에이전트·서브에이전트·도구·루프·패키지·외부 데이터 아키텍처(브라우저로 열기) |
| `requirements.txt` | 파이썬 패키지(.venv용) |
| `.claude/skills/ffb-seasonality/` | FFB 생산성 분석: 보고서 양식, 입력 양식·분석 스크립트 |
| `docs/Skill목록.md` | Skill별 용도·명령·검증·한계 정리 |
| `global/CLAUDE.md` | 전역 지침 사본 (모든 프로젝트 공통) |
| `global/settings.portable.json` | 전역 설정 중 PC 간 이동 가능한 항목 |

- `data/`(MMR 원본·DB·검색 색인)와 `outputs/`(산출물), `.venv/`는 Git에 포함하지 않음.

## 새 노트북 설치 절차

1. Claude Code, Git, Python 3.11 이상 설치. 가상환경 생성 후 패키지 설치:
   ```
   python -m venv .venv
   .venv\Scripts\pip install torch --index-url https://download.pytorch.org/whl/cpu
   .venv\Scripts\pip install -r requirements.txt
   ```
   - MMR 검색(mmr-rag)은 최초 실행 시 임베딩 모델(약 470MB)을 Hugging Face에서 1회 내려받음
   - Word 쪽수 확인(pages.ps1)은 Microsoft Word가 설치된 PC에서만 동작
   - 선택: 엑셀 수식 재계산 검증용 LibreOffice
2. 저장소 내려받기
   ```
   gh auth login
   gh repo clone grainchobo-alt/palm-work-protocol "업무 Protocol"
   ```
3. 전역 지침 복사: `global/CLAUDE.md` → `%USERPROFILE%\.claude\CLAUDE.md`
4. 전역 설정 반영
   - `global/settings.portable.json`의 항목을 `%USERPROFILE%\.claude\settings.json`에 병합함.
   - 대화 보존 1년(`cleanupPeriodDays: 365`), 플러그인, 모델 설정 포함.
   - 기존 PC의 Orca hooks·상태표시줄은 PC 전용 설정이라 제외함.
5. 플러그인 설치: Claude Code에서 `/plugin`으로 settings의 플러그인(oh-my-claudecode, document-skills)을 설치함.
6. 확인: 프로젝트 폴더에서 Claude Code 실행 후 `/memory`로 CLAUDE.md·업무정의서 로드 여부 확인, `/palm-dcf` 등 Skill 목록 확인.

## 갱신
- 지침·Skill 수정 후 `git add -A; git commit -m "<내용>"; git push`
- 다른 PC에서 `git pull`로 반영함.
