"""배정 실행 및 결과 리포트"""

import random
from dataclasses import dataclass, field

from .engine import Engine
from .errors import ConditionError
from .pairs import build_together_groups, match_avoid_pairs
from .rules import build_rules, class_sizes
from .utils import class_label


@dataclass
class AssignmentResult:
    assign: list
    rules: list
    avoid_pairs: list
    warnings: list
    penalty: float
    together_pairs: list = field(default_factory=list)
    together_groups: list = field(default_factory=list)


def assign_classes(table, specs, avoid_entries, num_classes, progress=None, seed=None, together_entries=None):
    n = len(table)
    if num_classes > n:
        raise ConditionError([f"편성 반 개수({num_classes})가 학생 수({n})보다 많습니다."])
    rng = random.Random(seed)
    rules, warnings = build_rules(table, specs, num_classes, rng)
    avoid_idx = match_avoid_pairs(table, avoid_entries)
    t_groups, t_pairs, t_warn = build_together_groups(table, together_entries or [], avoid_entries, num_classes)
    warnings += t_warn

    engine = Engine(n, num_classes, rules, avoid_idx, rng, t_groups)
    iterations = int(min(400000, max(80000, n * 400)))
    restarts = 4 if n <= 800 else 2
    assign, penalty = engine.solve(iterations, restarts, progress)
    return AssignmentResult(assign, rules, avoid_idx, warnings, penalty, t_pairs, t_groups)


def build_report(table, result, num_classes):
    assign = result.assign
    sizes = class_sizes(assign, num_classes)

    columns = [("반", [class_label(c) for c in range(num_classes)]), ("인원", sizes)]
    seen = {"반", "인원"}
    verify_rows = []
    for rule in result.rules:
        ev = rule.evaluate(assign, num_classes)
        for header, values in ev["columns"]:
            if header not in seen:
                seen.add(header)
                columns.append((header, values))
        verify_rows.append(
            [
                "조건",
                f"[{rule.spec.row}행] {rule.label} (중요도 {rule.spec.importance})",
                ev["text"],
                "양호" if ev["ok"] else "확인 필요",
            ]
        )

    unresolved = [(class_label(assign[i]), i, j) for i, j in result.avoid_pairs if assign[i] == assign[j]]
    if result.avoid_pairs:
        verify_rows.append(
            [
                "기피",
                f"기피관계 {len(result.avoid_pairs)}쌍 분리",
                f"{len(result.avoid_pairs) - len(unresolved)}쌍 분리 성공, {len(unresolved)}쌍 같은 반",
                "양호" if not unresolved else "확인 필요",
            ]
        )
    if result.together_pairs:
        apart = [(i, j) for i, j in result.together_pairs if assign[i] != assign[j]]
        verify_rows.append(
            [
                "강제합반",
                f"강제합반 {len(result.together_pairs)}쌍({len(result.together_groups)}그룹) 같은 반",
                f"{len(result.together_pairs) - len(apart)}쌍 같은 반, {len(apart)}쌍 다른 반",
                "양호" if not apart else "확인 필요",
            ]
        )
    for w in result.warnings:
        verify_rows.append(["경고", w, "", ""])

    class_headers = [h for h, _ in columns]
    class_rows = [
        [col_vals[c] for _, col_vals in columns]
        for c in range(num_classes)
    ]
    verify_headers = ["구분", "조건 내용", "결과", "판정"]
    return class_headers, class_rows, verify_headers, verify_rows, unresolved
