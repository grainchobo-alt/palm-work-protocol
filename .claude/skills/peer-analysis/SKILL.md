---
name: peer-analysis
description: 인도네시아 팜 경쟁사(동종업체) 분석 보고서 작성. 생산성 지표(OER·KER·Yield·FFB 조달 구조)와 재무지표, 투자·사업구조 동향을 비교하는 요청 시 사용.
---

# peer-analysis

1. 보고서 구조와 장별 작성 기준은 [템플릿.md](템플릿.md)를 따름.
2. 작성 기준은 `docs/업무정의서.md` 1.5(경쟁사 분석), 2장(데이터·수치), 3.1(보고서)을 따름.
3. 수치 수집은 데이터 입력 양식(xlsx)에 먼저 정리한 후 보고서 표로 옮김.
   ```
   python scripts/build_data_template.py --out outputs/peer-analysis/<기준분기>_peer_data.xlsx [--quarters 2Q26,1Q26,...]
   ```
4. 최신 공시·시세는 기억에 의존하지 않고 검색해 출처·기준일을 기재함. 사내 수치는 검색어에 넣지 않음.
5. 회사별 지표 정의 차이(External vs Plasma, OER 산출 기준)는 주석으로 명기하고, 정의가 같은 회사끼리만 직접 비교함.
