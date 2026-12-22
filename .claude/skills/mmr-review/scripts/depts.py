"""MMR 분과(부서)명 표준화.

월마다 현지 파일명이 다름(예: R&D / RnD / Research and Development, OMS / Estate / Operational Estate).
누적 관리·검색은 아래 표준 분과명으로 통일함. 새 표기가 나오면 ALIASES에 추가함.
"""
import re

# 표준 분과명 (보고서 정렬 순서)
DEPTS = [
    "Operational Estate", "MCR", "Engineering", "Commercial", "A&CI", "R&D",
    "Seed Commercial", "Procurement", "CA·Legal·Plasma", "Sustainability", "IA", "HR", "종합",
]

# (정규식, 표준명) — 위에서부터 먼저 맞는 것을 적용. 파일명 소문자 기준
ALIASES = [
    (r"seed[\s_-]*commercial|종자", "Seed Commercial"),
    (r"(?<![a-z])mcr(?![a-z])", "MCR"),
    (r"a&ci|(?<![a-z])aci(?![a-z])", "A&CI"),
    (r"r&d|(?<![a-z])rnd(?![a-z])|research", "R&D"),
    (r"legal", "CA·Legal·Plasma"),
    (r"commercial", "Commercial"),
    (r"engineering", "Engineering"),
    (r"intern?al\s*audit|(?<![a-z])ia(?![a-z])", "IA"),
    (r"procurement|구매", "Procurement"),
    (r"sustainability|지속가능", "Sustainability"),
    (r"(?<![a-z])hr(?![a-z])", "HR"),
    (r"(?<![a-z])oms(?![a-z])|estate|운영관리", "Operational Estate"),
    (r"통합|종합|summary", "종합"),
]


def canonical(name: str) -> str:
    s = re.sub(r"[()]", " ", name.lower())
    for pat, dept in ALIASES:
        if re.search(pat, s):
            return dept
    return name


def order(dept: str) -> int:
    return DEPTS.index(dept) if dept in DEPTS else len(DEPTS)


if __name__ == "__main__":
    import sys
    for a in sys.argv[1:]:
        print(f"{a} -> {canonical(a)}")
