"""조건 모델: 조건 종류별 평가 함수(빌더) 구성"""

import itertools
import math
from dataclasses import dataclass, field

from .conditions import RuleSpec, describe_spec
from .constants import IMPORTANCE_WEIGHT, OP_TO_LABEL
from .errors import ConditionError
from .utils import extract_given_name, format_number, norm_text, parse_number


@dataclass
class RuleModel:
    spec: RuleSpec
    label: str
    weight: float
    channels: list = field(default_factory=list)
    pairs: list = field(default_factory=list)
    load_extra: list = None
    group_labels: list = None
    group_count: int = 0
    evaluate: object = None


def class_sizes(assign, k):
    sizes = [0] * k
    for c in assign:
        sizes[c] += 1
    return sizes


def _numeric_column(table, sp, warnings, errors):
    col_vals = table[sp.column]
    vals, bad, empty = [], [], 0
    for i, raw in enumerate(col_vals):
        if norm_text(raw) == "":
            vals.append(0.0)
            empty += 1
            continue
        x = parse_number(raw)
        if x is None:
            bad.append(i)
            vals.append(0.0)
        else:
            vals.append(x)
    pre = f"기본조건 시트 {sp.row}행: "
    if bad:
        sample = norm_text(col_vals[bad[0]])
        errors.append(pre + f"'{sp.column}' 열에 숫자가 아닌 값이 {len(bad)}개 있습니다. (예: {sample})")
        return None
    if empty:
        warnings.append(f"'{sp.column}' 열의 빈 칸 {empty}개는 0으로 계산했습니다. ({sp.kind}, {sp.row}행)")
    return vals


def _std(vals):
    m = sum(vals) / len(vals)
    return math.sqrt(sum((x - m) ** 2 for x in vals) / len(vals))


def build_matcher(table, sp, errors):
    pre = f"기본조건 시트 {sp.row}행: "
    raw = table[sp.column]
    texts = [norm_text(v) for v in raw]
    nums = [parse_number(v) for v in raw]
    numeric_col = all(n is not None for n, t in zip(nums, texts) if t != "")
    crit_text = norm_text(sp.value)
    try:
        crit_num = float(crit_text)
    except ValueError:
        crit_num = None

    if sp.op in (">=", ">", "<=", "<"):
        if not numeric_col or crit_num is None:
            errors.append(
                pre + f"'{sp.column} {OP_TO_LABEL[sp.op]} {crit_text}'은 숫자끼리만 비교할 수 있습니다. "
                f"열과 기준값이 숫자인지 확인해 주세요."
            )
            return None
        ops = {
            ">=": lambda x: x >= crit_num,
            ">": lambda x: x > crit_num,
            "<=": lambda x: x <= crit_num,
            "<": lambda x: x < crit_num,
        }
        f = ops[sp.op]
        return [(t != "" and n is not None and f(n)) for n, t in zip(nums, texts)]

    if numeric_col and crit_num is not None:
        eq = [(t != "" and n is not None and abs(n - crit_num) < 1e-9) for n, t in zip(nums, texts)]
    else:
        eq = [t == crit_text for t in texts]
    return eq if sp.op == "==" else [not e for e in eq]


def _col_header(sp):
    return f"{sp.column}{OP_TO_LABEL[sp.op]}{norm_text(sp.value)}"


def _range_text(vals, unit=""):
    lo, hi = min(vals), max(vals)
    return f"{lo}{unit}" if lo == hi else f"{lo}~{hi}{unit}"


def _build_separate(table, sp, k, rng, warnings, errors, ctx):
    is_name_col = norm_text(sp.column) == "이름"
    if is_name_col:
        texts = [extract_given_name(v) for v in table[sp.column]]
        unit_label = "이름(성 제외)"
    else:
        texts = [norm_text(v) for v in table[sp.column]]
        unit_label = sp.column

    groups = {}
    for i, t in enumerate(texts):
        if t:
            groups.setdefault(t, []).append(i)
    groups = {t: g for t, g in groups.items() if len(g) >= 2}
    pairs = []
    for t, g in groups.items():
        if len(g) > 30:
            errors.append(
                f"기본조건 시트 {sp.row}행: '{unit_label}' 값 '{t}'을 가진 학생이 {len(g)}명입니다. "
                f"'같은 값 분리'에는 값이 거의 겹치지 않는 열(예: 이름)을 사용해 주세요."
            )
            return None
        if len(g) > k:
            warnings.append(
                f"'{unit_label}' 값 '{t}' 학생이 {len(g)}명으로 반 수({k})보다 많아 모두 분리할 수 없습니다. ({sp.row}행)"
            )
        pairs.extend(itertools.combinations(g, 2))

    def evaluate(assign, k_):
        bad = [t for t, g in groups.items() if len({assign[i] for i in g}) < len(g)]
        if not groups:
            return dict(text=f"'{unit_label}' 값이 같은 학생이 없습니다.", ok=True, columns=[])
        text = f"같은 {unit_label} 값 {len(groups)}그룹 중 {len(groups) - len(bad)}그룹 분리 성공"
        if bad:
            text += f" / 같은 반에 남은 그룹: {', '.join(bad[:5])}"
        return dict(text=text, ok=not bad, columns=[])

    return RuleModel(sp, describe_spec(sp), IMPORTANCE_WEIGHT[sp.importance], pairs=pairs, evaluate=evaluate)


def _build_groupspread(table, sp, k, rng, warnings, errors, ctx):
    n = len(table)
    texts = [norm_text(v) for v in table[sp.column]]
    members = {}
    for i, t in enumerate(texts):
        if t:
            members.setdefault(t, []).append(i)
    members = {t: g for t, g in members.items() if len(g) >= 2}
    pre = f"기본조건 시트 {sp.row}행: "
    if not members:
        warnings.append(f"'{sp.column}' 열에 같은 값을 가진 학생이 없어 '같은 값 분산'을 건너뜁니다. ({sp.row}행)")
        return None
    if len(members) > 100:
        errors.append(
            pre + f"'{sp.column}' 열의 값 종류가 {len(members)}개로 너무 많습니다. "
            f"'같은 값 분산'에는 현재반처럼 값 종류가 적은 열을 사용해 주세요."
        )
        return None
    labels = [-1] * n
    sizes = []
    for gi, (_, g) in enumerate(members.items()):
        sizes.append(len(g))
        for i in g:
            labels[i] = gi
    pairs_random = sum(s * (s - 1) / 2 for s in sizes) / k

    def _min_pairs(s):
        q, r = divmod(s, k)
        return r * ((q + 1) * q // 2) + (k - r) * (q * (q - 1) // 2)

    pairs_min = sum(_min_pairs(s) for s in sizes)
    header = f"{sp.column} 최다 인원"

    def evaluate(assign, k_):
        counts = [[0] * k_ for _ in sizes]
        for i, g in enumerate(labels):
            if g >= 0:
                counts[g][assign[i]] += 1
        same_pairs = sum(x * (x - 1) // 2 for row in counts for x in row)
        worst = max(counts[g][c] - sizes[g] / k_ for g in range(len(sizes)) for c in range(k_))
        per_class_max = [max(counts[g][c] for g in range(len(sizes))) for c in range(k_)]
        text = (
            f"같은 {sp.column} 학생끼리 같은 반이 된 쌍 {same_pairs}쌍 "
            f"(무작위 배치 약 {pairs_random:.0f}쌍, 이론상 최소 {pairs_min}쌍), 새 반마다 같은 {sp.column} 최대 {max(per_class_max)}명"
        )
        return dict(text=text, ok=worst <= 1.0, columns=[(header, per_class_max)])

    return RuleModel(
        sp, describe_spec(sp), IMPORTANCE_WEIGHT[sp.importance],
        group_labels=labels, group_count=len(sizes), evaluate=evaluate,
    )


def _build_ratio(table, sp, k, rng, warnings, errors, ctx):
    n = len(table)
    texts = [norm_text(v) for v in table[sp.column]]
    cats = sorted({t for t in texts if t})
    pre = f"기본조건 시트 {sp.row}행: "
    if len(cats) < 2:
        warnings.append(f"'{sp.column}' 열의 값 종류가 1개뿐이라 '비율 균형'을 건너뜁니다. ({sp.row}행)")
        return None
    if len(cats) > 20:
        errors.append(pre + f"'{sp.column}' 열의 값 종류가 {len(cats)}개로 너무 많습니다. '비율 균형'에는 값 종류가 적은 열(예: 성별)을 사용해 주세요.")
        return None
    share = {c: texts.count(c) / n for c in cats}
    channels = [([1.0 if t == c else 0.0 for t in texts], share[c], 0.0) for c in cats]

    def evaluate(assign, k_):
        sizes = class_sizes(assign, k_)
        counts = {c: [0] * k_ for c in cats}
        for i, t in enumerate(texts):
            if t:
                counts[t][assign[i]] += 1
        dev = max(abs(counts[c][j] - share[c] * sizes[j]) for c in cats for j in range(k_))
        text = " / ".join(f"{c} 반별 {_range_text(counts[c], '명')}" for c in cats)
        text += f" (전체 비율 대비 최대 편차 {dev:.1f}명)"
        cols = [(f"{sp.column}:{c}", counts[c]) for c in cats]
        return dict(text=text, ok=dev <= 1.0, columns=cols)

    return RuleModel(sp, describe_spec(sp), IMPORTANCE_WEIGHT[sp.importance], channels=channels, evaluate=evaluate)


def _build_mean(table, sp, k, rng, warnings, errors, ctx):
    x = _numeric_column(table, sp, warnings, errors)
    if x is None:
        return None
    n = len(x)
    sd = _std(x)
    if sd < 1e-12:
        warnings.append(f"'{sp.column}' 열의 값이 모두 같아 '평균 균형'을 건너뜁니다. ({sp.row}행)")
        return None
    mu = sum(x) / n
    channels = [([xi / sd for xi in x], mu / sd, 0.0)]

    def evaluate(assign, k_):
        sizes = class_sizes(assign, k_)
        sums = [0.0] * k_
        for i, c in enumerate(assign):
            sums[c] += x[i]
        means = [sums[j] / sizes[j] if sizes[j] else 0.0 for j in range(k_)]
        spread = max(means) - min(means)
        text = f"반 평균 {min(means):.2f} ~ {max(means):.2f} (전체 평균 {mu:.2f}, 반 간 차이 {spread:.2f})"
        return dict(text=text, ok=spread <= 0.15 * sd, columns=[(f"{sp.column} 평균", [round(m, 2) for m in means])])

    return RuleModel(sp, describe_spec(sp), IMPORTANCE_WEIGHT[sp.importance], channels=channels, evaluate=evaluate)


def _build_sum(table, sp, k, rng, warnings, errors, ctx):
    x = _numeric_column(table, sp, warnings, errors)
    if x is None:
        return None
    sd = _std(x)
    if sd < 1e-12:
        warnings.append(f"'{sp.column}' 열의 값이 모두 같아 '합계 균형'을 건너뜁니다. ({sp.row}행)")
        return None
    total = sum(x) / sd
    channels = [([xi / sd for xi in x], 0.0, total / k)]

    def evaluate(assign, k_):
        sums = [0.0] * k_
        for i, c in enumerate(assign):
            sums[c] += x[i]
        spread = max(sums) - min(sums)
        text = f"반별 합계 {format_number(min(sums))} ~ {format_number(max(sums))} (차이 {format_number(spread)})"
        return dict(text=text, ok=spread <= max(1.0, sd), columns=[(f"{sp.column} 합", [format_number(s) for s in sums])])

    return RuleModel(sp, describe_spec(sp), IMPORTANCE_WEIGHT[sp.importance], channels=channels, evaluate=evaluate)


def _build_spread(table, sp, k, rng, warnings, errors, ctx):
    match = build_matcher(table, sp, errors)
    if match is None:
        return None
    m = sum(match)
    if m == 0:
        warnings.append(f"[{sp.column} {OP_TO_LABEL[sp.op]} {norm_text(sp.value)}]에 해당하는 학생이 없어 '조건학생 분산'을 건너뜁니다. ({sp.row}행)")
        return None
    v = [1.0 if t else 0.0 for t in match]
    channels = [(v, 0.0, m / k)]
    header = _col_header(sp)

    def evaluate(assign, k_):
        counts = [0] * k_
        for i, t in enumerate(match):
            if t:
                counts[assign[i]] += 1
        text = f"해당 학생 {m}명, 반별 {_range_text(counts, '명')}"
        return dict(text=text, ok=max(counts) - min(counts) <= 1, columns=[(header, counts)])

    return RuleModel(sp, describe_spec(sp), IMPORTANCE_WEIGHT[sp.importance], channels=channels, evaluate=evaluate)


def _build_adjust(table, sp, k, rng, warnings, errors, ctx):
    match = build_matcher(table, sp, errors)
    if match is None:
        return None
    m = sum(match)
    if m == 0:
        warnings.append(f"[{sp.column} {OP_TO_LABEL[sp.op]} {norm_text(sp.value)}]에 해당하는 학생이 없어 '인원 조정'을 건너뜁니다. ({sp.row}행)")
        return None
    extra = [sp.extra + 0.15 if t else 0.0 for t in match]
    ctx["adjust"].append((match, sp.extra))
    header = _col_header(sp)

    def evaluate(assign, k_):
        sizes = class_sizes(assign, k_)
        counts = [0] * k_
        for i, t in enumerate(match):
            if t:
                counts[assign[i]] += 1
        loads = [float(s) for s in sizes]
        for mt, ex in ctx["adjust"]:
            for i, t in enumerate(mt):
                if t:
                    loads[assign[i]] += ex
        spread = max(loads) - min(loads)
        text = (
            f"해당 학생 반별 {_range_text(counts, '명')}, 반 인원 {_range_text(sizes, '명')} "
            f"(인원 조정을 모두 반영한 반 간 차이 {spread:.1f}명)"
        )
        return dict(text=text, ok=spread <= 2.0, columns=[(header, counts)])

    return RuleModel(
        sp, describe_spec(sp), IMPORTANCE_WEIGHT[sp.importance], load_extra=extra, evaluate=evaluate
    )


def _build_topbottom(table, sp, k, rng, warnings, errors, ctx):
    x = _numeric_column(table, sp, warnings, errors)
    if x is None:
        return None
    n = len(x)
    p = parse_number(sp.value)
    cnt = max(1, int(round(n * p / 100.0)))
    order = sorted(range(n), key=lambda i: (x[i], rng.random()))
    low, high = set(order[:cnt]), set(order[-cnt:])
    v_low = [1.0 if i in low else 0.0 for i in range(n)]
    v_high = [1.0 if i in high else 0.0 for i in range(n)]
    channels = [(v_high, 0.0, cnt / k), (v_low, 0.0, cnt / k)]
    hi_thr = format_number(min(x[i] for i in high))
    lo_thr = format_number(max(x[i] for i in low))
    pt = norm_text(sp.value)

    def evaluate(assign, k_):
        ch = [0] * k_
        cl = [0] * k_
        for i in range(n):
            if i in high:
                ch[assign[i]] += 1
            if i in low:
                cl[assign[i]] += 1
        text = (
            f"상위 {pt}%({hi_thr} 이상, {cnt}명) 반별 {_range_text(ch, '명')} / "
            f"하위 {pt}%({lo_thr} 이하, {cnt}명) 반별 {_range_text(cl, '명')}"
        )
        ok = max(ch) - min(ch) <= 1 and max(cl) - min(cl) <= 1
        return dict(text=text, ok=ok, columns=[(f"{sp.column} 상위{pt}%", ch), (f"{sp.column} 하위{pt}%", cl)])

    return RuleModel(sp, describe_spec(sp), IMPORTANCE_WEIGHT[sp.importance], channels=channels, evaluate=evaluate)


_BUILDERS = {
    "같은 값 분리": _build_separate,
    "같은 값 분산": _build_groupspread,
    "비율 균형": _build_ratio,
    "평균 균형": _build_mean,
    "합계 균형": _build_sum,
    "조건학생 분산": _build_spread,
    "인원 조정": _build_adjust,
    "상하위 분산": _build_topbottom,
}


def build_rules(table, specs, k, rng):
    errors, warnings, rules = [], [], []
    ctx = {"adjust": []}
    for sp in specs:
        if sp.column not in table.columns:
            errors.append(
                f"기본조건 시트 {sp.row}행: 학생명단에 '{sp.column}' 열이 없습니다. "
                f"(명단의 열: {', '.join(str(c) for c in table.columns)})"
            )
            continue
        rule = _BUILDERS[sp.kind](table, sp, k, rng, warnings, errors, ctx)
        if rule is not None:
            rules.append(rule)
    if errors:
        raise ConditionError(errors)
    return rules, warnings
