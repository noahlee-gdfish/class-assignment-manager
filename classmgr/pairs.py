"""기피관계 / 강제합반 매칭"""

from .constants import SHEET_AVOID, SHEET_TOGETHER
from .errors import ConditionError
from .utils import norm_text


def match_pair_entries(table, entries, sheet_name):
    by_key, by_id = {}, {}
    for i, (sid, name) in enumerate(zip(table["학생개인번호"], table["이름"])):
        key = (norm_text(sid), norm_text(name))
        by_key[key] = i
        by_id[key[0]] = key[1]
    result, errors = [], []
    for row, a, b in entries:
        ia, ib = by_key.get(a), by_key.get(b)
        if ia is None or ib is None:
            for x, i in ((a, ia), (b, ib)):
                if i is None:
                    if x[0] in by_id:
                        why = f"학생개인번호 {x[0]}의 이름은 '{by_id[x[0]]}'입니다"
                    else:
                        why = "학생명단에 없는 학생개인번호입니다"
                    errors.append(f"{sheet_name} 시트 {row}행: {x[0]},{x[1]} → {why}.")
            continue
        if ia == ib:
            errors.append(f"{sheet_name} 시트 {row}행: 같은 학생({a[0]},{a[1]})이 한 줄에 두 번 입력되었습니다.")
            continue
        result.append((row, ia, ib))
    if errors:
        raise ConditionError(errors)
    return result


def match_avoid_pairs(table, entries):
    rows = match_pair_entries(table, entries, SHEET_AVOID)
    return sorted({(min(i, j), max(i, j)) for _, i, j in rows})


def build_together_groups(table, together_entries, avoid_entries, num_classes):
    if not together_entries:
        return [], [], []
    rows = match_pair_entries(table, together_entries, SHEET_TOGETHER)
    n = len(table)
    parent = list(range(n))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    for _, i, j in rows:
        parent[find(i)] = find(j)
    members = {}
    for _, i, j in rows:
        for s in (i, j):
            members.setdefault(find(s), set()).add(s)
    groups = [sorted(g) for g in members.values()]

    errors, warnings = [], []
    ids = lambda i: f"{norm_text(table.value_at(i, '학생개인번호'))},{norm_text(table.value_at(i, '이름'))}"
    for row, i, j in match_pair_entries(table, avoid_entries, SHEET_AVOID):
        if find(i) == find(j):
            errors.append(
                f"{SHEET_AVOID} 시트 {row}행({ids(i)} ↔ {ids(j)})은 '{SHEET_TOGETHER}'에서 같은 반으로 묶여 있어 모순됩니다."
            )
    max_class = -(-n // num_classes)
    for g in groups:
        if len(g) > max_class:
            errors.append(
                f"'{SHEET_TOGETHER}'에서 이어진 학생 {len(g)}명({', '.join(ids(i) for i in g[:4])}{' …' if len(g) > 4 else ''})은 "
                f"한 반 인원(약 {max_class}명)보다 많아 같은 반에 넣을 수 없습니다."
            )
        names = [norm_text(table.value_at(i, "이름")) for i in g]
        if len(set(names)) < len(names):
            warnings.append(
                f"'{SHEET_TOGETHER}' 그룹({', '.join(ids(i) for i in g)})에 같은 이름의 학생이 있어 동명이인 분리 조건과 충돌합니다. 강제합반을 우선했습니다."
            )
    if errors:
        raise ConditionError(errors)
    pairs = sorted({(min(i, j), max(i, j)) for _, i, j in rows})
    return groups, pairs, warnings
