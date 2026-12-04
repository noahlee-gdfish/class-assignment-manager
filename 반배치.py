import html
import itertools
import math
import os
import queue
import random
import re
import sys
import threading
import zipfile
from dataclasses import dataclass, field

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
except ImportError:  # 화면이 없는 환경(테스트 등)
    tk = filedialog = messagebox = ttk = None

try:
    import winreg
except ImportError:
    winreg = None

from pathlib import Path
import sys


def _load_version(default: str = "1.01", filename: str = "VERSION.txt") -> str:
    candidates: list[Path] = []

    # PyInstaller 패키징 실행 시 번들 내부 또는 실행 파일 옆 경로 우선 확인
    if getattr(sys, "frozen", False):
        candidates.append(Path(sys.executable).resolve().parent / filename)
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            candidates.append(Path(meipass) / filename)
    else:
        candidates.append(Path(__file__).resolve().parent / filename)

    # 현재 작업 디렉토리 기준 fallback
    candidates.append(Path.cwd() / filename)

    seen: set[Path] = set()
    for path in candidates:
        resolved = path.resolve()
        if resolved in seen:
            continue
        seen.add(resolved)

        if resolved.is_file():
            content = resolved.read_text(encoding="utf-8-sig").strip()
            if content:
                # "VERSION = '1.01'" 또는 "1.01" 형태 모두 처리
                first_line = content.splitlines()[0].strip()
                if "=" in first_line:
                    first_line = first_line.split("=", 1)[1].strip()
                cleaned = first_line.strip().strip('"').strip("'").strip()
                if cleaned:
                    return cleaned

    return default


VERSION = _load_version("0.0", "VERSION.txt")

DEVELOPER = "백수고등어"
REG_PATH = r"Software\ClassAssignmentManager"
HWPX_TEMPLATE_NAME = "TEMPLATE.hwpx"

# 가나다 반 이름 (14개 반까지 기본 지원, 초과 시 가2 형태로 확장)
GANADA_SYLLABLES = [
    "가", "나", "다", "라", "마", "바", "사",
    "아", "자", "차", "카", "타", "파", "하",
]


def class_label(class_idx: int) -> str:
    """0-based 반 인덱스를 '가', '나', ... 형태의 문자열로 변환한다."""
    base_len = len(GANADA_SYLLABLES)
    syl = GANADA_SYLLABLES[class_idx % base_len]
    cycle = class_idx // base_len
    return syl if cycle == 0 else f"{syl}{cycle + 1}"


# ──────────────────────────────────────────────────────────────
# 조건 종류 / 중요도 / 비교 기호
# ──────────────────────────────────────────────────────────────
RULE_TYPES = [
    "같은 값 분리",
    "같은 값 분산",
    "비율 균형",
    "평균 균형",
    "합계 균형",
    "조건학생 분산",
    "인원 조정",
    "상하위 분산",
]
TYPES_NEED_OP = {"조건학생 분산", "인원 조정"}
TYPES_NEED_VALUE = {"조건학생 분산", "인원 조정", "상하위 분산"}
TYPES_NEED_EXTRA = {"인원 조정"}

IMPORTANCE_WEIGHT = {"필수": 1000.0, "높음": 10.0, "보통": 3.0, "낮음": 1.0}
AVOID_WEIGHT = IMPORTANCE_WEIGHT["필수"]

OP_ALIASES = {
    "≥": ">=", ">=": ">=", "=>": ">=",
    ">": ">",
    "≤": "<=", "<=": "<=", "=<": "<=",
    "<": "<",
    "=": "==", "==": "==",
    "≠": "!=", "!=": "!=", "<>": "!=",
}
OP_TO_LABEL = {">=": "≥", ">": ">", "<=": "≤", "<": "<", "==": "=", "!=": "≠"}

# 엑셀 시트 이름
SHEET_RULES = "기본조건"
SHEET_AVOID = "기피관계"
SHEET_TOGETHER = "강제합반"


# ──────────────────────────────────────────────────────────────
# 값 처리 헬퍼 & 학생명단 테이블
# ──────────────────────────────────────────────────────────────
def is_missing(v):
    if v is None:
        return True
    if isinstance(v, float) and math.isnan(v):
        return True
    return False


def norm_text(v):
    if is_missing(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def parse_number(v):
    s = norm_text(v)
    if s == "":
        return None
    try:
        return float(s)
    except ValueError:
        pass
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else None


def format_number(x):
    if abs(x - round(x)) < 1e-9:
        return int(round(x))
    return round(x, 2)


def increment_grade(raw_grade):
    """학년 값에 +1을 적용한다. (예: '3' -> '4', '3학년' -> '4학년')"""
    text = norm_text(raw_grade)
    if not text:
        return ""
    num = parse_number(text)
    if num is not None:
        next_val = int(round(num)) + 1
        if "학년" in text and re.fullmatch(r"\d+\s*학년", text):
            return f"{next_val}학년"
        return str(next_val)
    return f"{text}+1"


def sort_key_code(val):
    s = norm_text(val)
    return (0, int(s)) if s.isdigit() else (1, s)


def norm_header(v):
    return re.sub(r"\s+", "", norm_text(v))


class StudentTable:
    def __init__(self, columns, rows):
        self.columns = list(columns)
        self._rows = [list(r) for r in rows]
        self._col_idx = {col: idx for idx, col in enumerate(self.columns)}
        self._col_cache = {}

    def __len__(self):
        return len(self._rows)

    def has_col(self, col_name):
        return col_name in self._col_idx

    def __getitem__(self, col_name):
        if col_name not in self._col_idx:
            raise KeyError(col_name)
        if col_name not in self._col_cache:
            ci = self._col_idx[col_name]
            self._col_cache[col_name] = [row[ci] if ci < len(row) else None for row in self._rows]
        return self._col_cache[col_name]

    def value_at(self, row_idx, col_name):
        if col_name not in self._col_idx:
            return None
        ci = self._col_idx[col_name]
        row = self._rows[row_idx]
        return row[ci] if ci < len(row) else None


def load_student_table(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        raise ConditionError(
            ["구형 .xls 파일은 지원하지 않습니다. 엑셀에서 .xlsx 파일로 저장한 뒤 선택해 주세요."]
        )
    if ext not in (".xlsx", ".xlsm"):
        raise ConditionError([f"학생명단 파일은 .xlsx 형식이어야 합니다: {os.path.basename(path)}"])

    wb = None
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb["학생명단"] if "학생명단" in wb.sheetnames else wb.active
        row_iter = ws.iter_rows(values_only=True)

        header_row = None
        buffered_rows = []
        for _ in range(20):
            r = next(row_iter, None)
            if r is None:
                break
            normed = {norm_header(v) for v in r if norm_text(v) != ""}
            if "고유번호" in normed and "이름" in normed:
                header_row = r
                break
            buffered_rows.append(r)

        if header_row is None:
            if not buffered_rows:
                return StudentTable([], [])
            header_row = buffered_rows[0]
            remaining = buffered_rows[1:]
        else:
            remaining = []

        columns = []
        valid_indices = []
        for idx, h in enumerate(header_row):
            name = norm_text(h)
            if name:
                columns.append(name)
                valid_indices.append(idx)

        rows = []
        for raw_row in itertools.chain(remaining, row_iter):
            picked = [raw_row[idx] if idx < len(raw_row) else None for idx in valid_indices]
            if any(norm_text(v) != "" for v in picked):
                rows.append(picked)

        return StudentTable(columns, rows)
    finally:
        if wb is not None:
            wb.close()


def _resolve_hwpx_template_path() -> str:
    candidates = []
    if hasattr(sys, "_MEIPASS"):
        candidates.append(os.path.join(sys._MEIPASS, HWPX_TEMPLATE_NAME))
    candidates.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), HWPX_TEMPLATE_NAME))
    candidates.append(os.path.join(os.getcwd(), HWPX_TEMPLATE_NAME))
    for p in candidates:
        if p and os.path.isfile(p):
            return p
    raise FileNotFoundError(
        f"HWPX 템플릿 파일('{HWPX_TEMPLATE_NAME}')을 찾을 수 없습니다."
    )


# ──────────────────────────────────────────────────────────────
# 기본조건 엑셀 읽기 (형식 검사)
# ──────────────────────────────────────────────────────────────
class ConditionError(Exception):
    def __init__(self, messages):
        super().__init__("\n".join(messages))
        self.messages = list(messages)


@dataclass
class RuleSpec:
    row: int
    kind: str
    column: str
    op: str = ""
    value: object = None
    extra: float = None
    importance: str = "보통"
    memo: str = ""


def describe_spec(s):
    cond = ""
    if s.op:
        cond = f"[{s.column} {OP_TO_LABEL[s.op]} {norm_text(s.value)}]"
    if s.kind == "같은 값 분리":
        return f"{s.column} 값이 같은 학생은 서로 다른 반에 배치"
    if s.kind == "같은 값 분산":
        return f"{s.column} 값이 같은 학생끼리 같은 반에 몰리지 않게 고르게 분산"
    if s.kind == "비율 균형":
        return f"{s.column} 값별 비율을 모든 반이 전체 비율과 비슷하게 배치"
    if s.kind == "평균 균형":
        return f"{s.column} 평균이 반마다 비슷하도록 배치"
    if s.kind == "합계 균형":
        return f"{s.column} 합계가 반마다 비슷하도록 배치"
    if s.kind == "조건학생 분산":
        return f"{cond} 학생이 한 반에 몰리지 않게 고르게 배치"
    if s.kind == "인원 조정":
        return f"{cond} 학생이 있는 반은 학생 1명당 {norm_text(s.extra)}명씩 인원을 줄임"
    if s.kind == "상하위 분산":
        return f"{s.column} 상위·하위 각 {norm_text(s.value)}% 학생이 한 반에 몰리지 않게 배치"
    return s.kind


def read_condition_workbook(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".txt", ".csv"):
        raise ConditionError(
            [
                "조건은 엑셀 파일(.xlsx)의 '기본조건' 시트로 입력합니다.",
                "조건 양식(.xlsx)을 준비한 뒤 선택해 주세요.",
            ]
        )
    if ext not in (".xlsx", ".xlsm"):
        raise ConditionError([f"조건 파일은 .xlsx 형식이어야 합니다: {os.path.basename(path)}"])

    wb = None
    try:
        wb = load_workbook(path, data_only=True)
    except Exception as e:
        raise ConditionError([f"조건 파일을 열 수 없습니다: {e}"])

    try:
        if SHEET_RULES in wb.sheetnames:
            ws = wb[SHEET_RULES]
        elif "조건" in wb.sheetnames:
            ws = wb["조건"]
        else:
            raise ConditionError([f"'{SHEET_RULES}' 시트를 찾을 수 없습니다. 조건 양식을 사용했는지 확인해 주세요."])

        header_row = None
        for r in range(1, min(ws.max_row, 30) + 1):
            if "조건유형" in [norm_header(c.value) for c in ws[r]]:
                header_row = r
                break
        if header_row is None:
            raise ConditionError(
                ["'기본조건' 시트에서 머리글('조건 유형' 칸)을 찾지 못했습니다. 조건 양식을 사용했는지 확인해 주세요."]
            )

        col_of = {}
        for c in ws[header_row]:
            key = norm_header(c.value)
            if key:
                col_of[key] = c.column
        needed = ["사용", "조건유형", "대상열", "비교", "기준값", "줄일인원", "중요도"]
        missing = [h for h in needed if h not in col_of]
        if missing:
            raise ConditionError([f"머리글이 빠져 있습니다: {', '.join(missing)} (양식의 머리글을 바꾸지 마세요)"])
        memo_col = col_of.get("메모")

        type_map = {t.replace(" ", ""): t for t in RULE_TYPES}
        errors = []
        specs = []
        for r in range(header_row + 1, ws.max_row + 1):
            vals = {name: ws.cell(row=r, column=col_of[name]).value for name in needed}
            if all(norm_text(v) == "" for v in vals.values()):
                continue
            pre = f"기본조건 시트 {r}행: "
            use = norm_text(vals["사용"])
            if use == "":
                errors.append(pre + "'사용' 칸에서 '사용' 또는 '안함'을 선택해 주세요.")
                continue
            if use not in ("사용", "안함"):
                errors.append(pre + f"'사용' 칸에는 '사용' 또는 '안함'만 입력할 수 있습니다. (입력값: {use})")
                continue
            if use == "안함":
                continue

            before = len(errors)
            kind = type_map.get(norm_header(vals["조건유형"]))
            if kind is None:
                errors.append(pre + f"조건 유형이 올바르지 않습니다. (입력값: {norm_text(vals['조건유형']) or '빈 칸'})")
                continue
            column = norm_text(vals["대상열"])
            if column == "":
                errors.append(pre + "'대상 열'을 선택해 주세요.")

            op = ""
            if kind in TYPES_NEED_OP:
                raw_op = norm_text(vals["비교"])
                op = OP_ALIASES.get(raw_op, "")
                if not op:
                    errors.append(pre + f"'비교' 칸을 목록에서 선택해 주세요. (입력값: {raw_op or '빈 칸'})")

            value = vals["기준값"]
            if kind in TYPES_NEED_VALUE and norm_text(value) == "":
                errors.append(pre + "'기준값'을 입력해 주세요.")
            if kind == "상하위 분산" and norm_text(value) != "":
                num = parse_number(value)
                if num is None or not (0 < num < 50):
                    errors.append(pre + "'상하위 분산'의 기준값은 1~49 사이 숫자(%)여야 합니다.")

            extra = None
            if kind in TYPES_NEED_EXTRA:
                extra = parse_number(vals["줄일인원"])
                if extra is None or extra <= 0:
                    errors.append(pre + "'줄일 인원'에 0보다 큰 숫자를 입력해 주세요. (예: 1)")

            importance = norm_text(vals["중요도"])
            if kind == "인원 조정":
                importance = "필수"
            if importance not in IMPORTANCE_WEIGHT:
                errors.append(pre + f"'중요도'를 목록(필수/높음/보통/낮음)에서 선택해 주세요. (입력값: {importance or '빈 칸'})")

            if len(errors) == before:
                memo = norm_text(ws.cell(row=r, column=memo_col).value) if memo_col else ""
                specs.append(RuleSpec(r, kind, column, op, value, extra, importance, memo))

        if errors:
            raise ConditionError(errors)
        return specs
    finally:
        wb.close()


def load_pair_sheets_from_roster(roster_path):
    ext = os.path.splitext(roster_path)[1].lower()
    if ext not in (".xlsx", ".xlsm"):
        raise ConditionError([f"학생명단 파일은 .xlsx 형식이어야 합니다: {os.path.basename(roster_path)}"])

    wb = None
    try:
        wb = load_workbook(roster_path, data_only=True)
    except Exception as e:
        raise ConditionError([f"학생명단 파일을 열 수 없습니다: {e}"])

    try:
        errors = []
        avoid_entries = _read_pair_sheet(wb, SHEET_AVOID, errors, required=False)
        together_entries = _read_pair_sheet(wb, SHEET_TOGETHER, errors, required=False)
        if errors:
            raise ConditionError(errors)
        return avoid_entries, together_entries
    finally:
        wb.close()


def _read_pair_sheet(wb, sheet_name, errors, required=True):
    if sheet_name not in wb.sheetnames:
        if required:
            errors.append(f"'{sheet_name}' 시트가 없습니다. 조건 양식을 확인하거나, 해당하는 학생이 없다면 빈 '{sheet_name}' 시트를 추가해 주세요.")
        return []
    ws = wb[sheet_name]
    header_row = None
    for r in range(1, min(ws.max_row, 30) + 1):
        if "고유번호1" in [norm_header(c.value) for c in ws[r]]:
            header_row = r
            break
    if header_row is None:
        errors.append(f"'{sheet_name}' 시트에서 머리글(고유번호1, 이름1, 고유번호2, 이름2)을 찾지 못했습니다.")
        return []
    col_of = {norm_header(c.value): c.column for c in ws[header_row] if norm_header(c.value)}
    names = ["고유번호1", "이름1", "고유번호2", "이름2"]
    if any(n not in col_of for n in names):
        errors.append(f"'{sheet_name}' 시트의 머리글이 올바르지 않습니다. (고유번호1, 이름1, 고유번호2, 이름2)")
        return []
    entries = []
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [norm_text(ws.cell(row=r, column=col_of[n]).value) for n in names]
        if not any(vals):
            continue
        if not all(vals):
            errors.append(f"{sheet_name} 시트 {r}행: 고유번호1, 이름1, 고유번호2, 이름2 네 칸을 모두 입력해 주세요.")
            continue
        entries.append((r, (vals[0], vals[1]), (vals[2], vals[3])))
    return entries


# ──────────────────────────────────────────────────────────────
# 조건 모델
# ──────────────────────────────────────────────────────────────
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
    texts = [norm_text(v) for v in table[sp.column]]
    groups = {}
    for i, t in enumerate(texts):
        if t:
            groups.setdefault(t, []).append(i)
    groups = {t: g for t, g in groups.items() if len(g) >= 2}
    pairs = []
    for t, g in groups.items():
        if len(g) > 30:
            errors.append(
                f"기본조건 시트 {sp.row}행: '{sp.column}' 값 '{t}'을 가진 학생이 {len(g)}명입니다. "
                f"'같은 값 분리'에는 값이 거의 겹치지 않는 열(예: 이름)을 사용해 주세요."
            )
            return None
        if len(g) > k:
            warnings.append(
                f"'{sp.column}' 값 '{t}' 학생이 {len(g)}명으로 반 수({k})보다 많아 모두 분리할 수 없습니다. ({sp.row}행)"
            )
        pairs.extend(itertools.combinations(g, 2))

    def evaluate(assign, k_):
        bad = [t for t, g in groups.items() if len({assign[i] for i in g}) < len(g)]
        if not groups:
            return dict(text=f"'{sp.column}' 값이 같은 학생이 없습니다.", ok=True, columns=[])
        text = f"같은 {sp.column} 값 {len(groups)}그룹 중 {len(groups) - len(bad)}그룹 분리 성공"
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


# ──────────────────────────────────────────────────────────────
# 배정 엔진
# ──────────────────────────────────────────────────────────────
class Engine:
    def __init__(self, n, k, rules, avoid_pairs, rng, together_groups=None):
        self.n, self.k, self.rng = n, k, rng

        load = [1.0] * n
        for r in rules:
            if r.load_extra is not None:
                for i, x in enumerate(r.load_extra):
                    load[i] += x
        self.load = load

        groups = {}
        for i, w in enumerate(load):
            groups.setdefault(round(w, 6), []).append(i)
        self.group_members = list(groups.values())
        self.group_of = [0] * n
        for gi, g in enumerate(self.group_members):
            for i in g:
                self.group_of[i] = gi

        self.blocks = [list(g) for g in (together_groups or []) if len(g) >= 2]
        self.block_of = [-1] * n
        for bi, g in enumerate(self.blocks):
            for i in g:
                self.block_of[i] = bi
        self.tpartners = [[] for _ in range(n)]
        for g in self.blocks:
            for x in range(len(g)):
                for y in range(x + 1, len(g)):
                    self.tpartners[g[x]].append((g[y], AVOID_WEIGHT))
                    self.tpartners[g[y]].append((g[x], AVOID_WEIGHT))
        self.has_tpairs = bool(self.blocks)
        self.swappable = [
            i for i in range(n)
            if self.block_of[i] < 0 and len(self.group_members[self.group_of[i]]) > 1
        ]

        self.raw = []
        for r in rules:
            for v, alpha, beta in r.channels:
                self.raw.append((v, alpha, beta, r.weight))

        self.graw = []
        for r in rules:
            if r.group_labels is not None:
                self.graw.append((r.group_labels, r.group_count, r.weight))

        self.partners = [[] for _ in range(n)]
        for r in rules:
            for i, j in r.pairs:
                self.partners[i].append((j, r.weight))
                self.partners[j].append((i, r.weight))
        for i, j in avoid_pairs:
            self.partners[i].append((j, AVOID_WEIGHT))
            self.partners[j].append((i, AVOID_WEIGHT))
        self.has_pairs = any(self.partners)

    def reset(self):
        n, k, rng = self.n, self.k, self.rng
        units = [[i] for i in range(n) if self.block_of[i] < 0] + [list(g) for g in self.blocks]
        rng.shuffle(units)
        units.sort(key=lambda u: -sum(self.load[i] for i in u))
        loads = [0.0] * k
        self.size = [0] * k
        self.cls = [0] * n
        for u in units:
            c = min(range(k), key=lambda c: (loads[c], self.size[c], rng.random()))
            for i in u:
                self.cls[i] = c
            loads[c] += sum(self.load[i] for i in u)
            self.size[c] += len(u)
        chs = []
        for v, alpha, beta, w in self.raw:
            T = [0.0] * k
            for i in range(n):
                T[self.cls[i]] += v[i]
            chs.append((v, alpha, beta, w, T))
        self.chs = chs
        grs = []
        for labels, ng, w in self.graw:
            counts = [[0] * k for _ in range(ng)]
            for i in range(n):
                if labels[i] >= 0:
                    counts[labels[i]][self.cls[i]] += 1
            grs.append((labels, counts, w))
        self.grs = grs

    def total_penalty(self):
        size, cls, k = self.size, self.cls, self.k
        pen = 0.0
        for v, alpha, beta, w, T in self.chs:
            for c in range(k):
                e = T[c] - alpha * size[c] - beta
                pen += w * e * e
        for labels, counts, w in self.grs:
            for row in counts:
                t = sum(row) / k
                for x in row:
                    pen += w * (x - t) ** 2
        for i in range(self.n):
            for j, w in self.partners[i]:
                if j > i and cls[i] == cls[j]:
                    pen += w
            for j, w in self.tpartners[i]:
                if j > i and cls[i] != cls[j]:
                    pen += w
        return pen

    def _pair_cost(self, s, c):
        cls = self.cls
        return sum(w for j, w in self.partners[s] if cls[j] == c)

    def _tcost(self, s, c):
        cls = self.cls
        return sum(w for j, w in self.tpartners[s] if cls[j] == c)

    def delta_swap(self, s1, s2):
        cls, size = self.cls, self.size
        a, b = cls[s1], cls[s2]
        d = 0.0
        for v, alpha, beta, w, T in self.chs:
            dv = v[s1] - v[s2]
            if dv == 0.0:
                continue
            ea = T[a] - alpha * size[a] - beta
            eb = T[b] - alpha * size[b] - beta
            d += 2.0 * w * dv * (eb - ea + dv)
        for labels, counts, w in self.grs:
            g1, g2 = labels[s1], labels[s2]
            if g1 == g2:
                continue
            if g1 >= 0:
                row = counts[g1]
                d += 2.0 * w * (row[b] - row[a] + 1)
            if g2 >= 0:
                row = counts[g2]
                d += 2.0 * w * (row[a] - row[b] + 1)
        if self.has_pairs:
            p1, p2 = self.partners[s1], self.partners[s2]
            if p1:
                d += self._pair_cost(s1, b) - self._pair_cost(s1, a)
                if p2:
                    for j, w in p1:
                        if j == s2:
                            d -= 2.0 * w
            if p2:
                d += self._pair_cost(s2, a) - self._pair_cost(s2, b)
        if self.has_tpairs:
            t1, t2 = self.tpartners[s1], self.tpartners[s2]
            if t1:
                d += self._tcost(s1, a) - self._tcost(s1, b)
                if t2:
                    for j, w in t1:
                        if j == s2:
                            d += 2.0 * w
            if t2:
                d += self._tcost(s2, b) - self._tcost(s2, a)
        return d

    def try_block(self, temp):
        rng, cls = self.rng, self.cls
        blk = self.blocks[rng.randrange(len(self.blocks))]
        a = cls[blk[0]]
        if any(cls[x] != a for x in blk):
            return
        b = rng.randrange(self.k - 1)
        if b >= a:
            b += 1
        used, swaps = set(), []
        for x in blk:
            g = self.group_members[self.group_of[x]]
            y = None
            for _ in range(40):
                c = g[rng.randrange(len(g))]
                if cls[c] == b and self.block_of[c] < 0 and c not in used:
                    y = c
                    break
            if y is None:
                return
            used.add(y)
            swaps.append((x, y))
        d = 0.0
        for x, y in swaps:
            d += self.delta_swap(x, y)
            self.apply_swap(x, y)
        keep = d < -1e-9 or (
            temp > 0.0 and (d <= 0.0 or (d < temp * 30.0 and rng.random() < math.exp(-d / temp)))
        )
        if not keep:
            for x, y in reversed(swaps):
                self.apply_swap(x, y)

    def apply_swap(self, s1, s2):
        cls = self.cls
        a, b = cls[s1], cls[s2]
        for v, alpha, beta, w, T in self.chs:
            dv = v[s1] - v[s2]
            if dv != 0.0:
                T[a] -= dv
                T[b] += dv
        for labels, counts, w in self.grs:
            g1, g2 = labels[s1], labels[s2]
            if g1 == g2:
                continue
            if g1 >= 0:
                counts[g1][a] -= 1
                counts[g1][b] += 1
            if g2 >= 0:
                counts[g2][b] -= 1
                counts[g2][a] += 1
        cls[s1], cls[s2] = b, a

    def anneal(self, iterations, progress=None):
        rng = self.rng
        cls = self.cls
        swappable = self.swappable
        blocks = self.blocks
        if not swappable and not blocks:
            if progress:
                progress(1.0)
            return
        group_members, group_of = self.group_members, self.group_of
        m = len(swappable)
        block_prob = 0.0 if not blocks else (1.0 if not swappable else 0.06)
        rand, randrange, exp = rng.random, rng.randrange, math.exp

        block_of = self.block_of

        def propose():
            s1 = swappable[randrange(m)]
            g = group_members[group_of[s1]]
            s2 = g[randrange(len(g))]
            if block_of[s2] >= 0:
                s2 = s1
            return s1, s2

        samples = []
        for _ in range(400 if swappable else 0):
            s1, s2 = propose()
            if cls[s1] != cls[s2]:
                d = self.delta_swap(s1, s2)
                if d > 0:
                    samples.append(d)
        samples.sort()
        med = samples[len(samples) // 2] if samples else 1.0
        t0 = max(med * 0.5, 1e-6)
        ratio = 0.002

        report_every = max(1, iterations // 50)
        for it in range(iterations):
            if progress and it % report_every == 0:
                progress(it / iterations)
            temp = t0 * ratio ** (it / iterations)
            if block_prob and (block_prob >= 1.0 or rand() < block_prob):
                self.try_block(temp)
                continue
            s1, s2 = propose()
            if cls[s1] == cls[s2]:
                continue
            d = self.delta_swap(s1, s2)
            if d <= 0.0 or (d < temp * 30.0 and rand() < exp(-d / temp)):
                self.apply_swap(s1, s2)

        for _ in range(iterations // 2):
            if block_prob and (block_prob >= 1.0 or rand() < block_prob):
                self.try_block(0.0)
                continue
            s1, s2 = propose()
            if cls[s1] == cls[s2]:
                continue
            if self.delta_swap(s1, s2) < -1e-9:
                self.apply_swap(s1, s2)
        if progress:
            progress(1.0)

    def solve(self, iterations, restarts=1, progress=None):
        best_cls, best_pen = None, None
        for r in range(restarts):
            self.reset()
            sub = None
            if progress:
                sub = lambda f, r=r: progress((r + f) / restarts)
            self.anneal(iterations, sub)
            pen = self.total_penalty()
            if best_pen is None or pen < best_pen:
                best_pen, best_cls = pen, list(self.cls)
        return best_cls, best_pen


# ──────────────────────────────────────────────────────────────
# 기피관계 / 강제합반 매칭
# ──────────────────────────────────────────────────────────────
def match_pair_entries(table, entries, sheet_name):
    by_key, by_id = {}, {}
    for i, (sid, name) in enumerate(zip(table["고유번호"], table["이름"])):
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
                        why = f"고유번호 {x[0]}의 이름은 '{by_id[x[0]]}'입니다"
                    else:
                        why = "학생명단에 없는 고유번호입니다"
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
    ids = lambda i: f"{norm_text(table.value_at(i, '고유번호'))},{norm_text(table.value_at(i, '이름'))}"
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


# ──────────────────────────────────────────────────────────────
# 배정 실행
# ──────────────────────────────────────────────────────────────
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


# ──────────────────────────────────────────────────────────────
# 결과 엑셀 저장
# ──────────────────────────────────────────────────────────────
def apply_header_filter(ws, num_cols, num_rows):
    if num_cols <= 0:
        return
    ws.auto_filter.ref = f"A1:{get_column_letter(num_cols)}{max(1, num_rows + 1)}"
    for col_idx in range(1, num_cols + 1):
        ws.cell(row=1, column=col_idx).font = Font(bold=True)


def align_column_right(ws, columns, col_name, start_row=2):
    if col_name not in columns:
        return
    col_idx = list(columns).index(col_name) + 1
    right = Alignment(horizontal="right", vertical="center")
    for row_idx in range(start_row, ws.max_row + 1):
        ws.cell(row=row_idx, column=col_idx).alignment = right


def autosize_columns(ws, min_width=8, max_width=60, start_row=1):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        longest = 0
        for c in col:
            if c.value is None or c.row < start_row:
                continue
            text = str(c.value)
            width = sum(2 if ord(ch) > 127 else 1 for ch in text)
            longest = max(longest, width)
        ws.column_dimensions[letter].width = max(min_width, min(max_width, longest + 3))


def _pct(part, total):
    return f"{part / total * 100:.1f}%" if total else "0.0%"


def build_summary_lines(table, num_classes, student_name, cond_name):
    total = len(table)
    cols = set(table.columns)
    no_col = lambda name: f"(학생명단에 '{name}' 열이 없어 계산할 수 없습니다)"
    lines = [f"전체 학생수: {total}명"]

    if "성별" in cols:
        counts = {}
        for v in table["성별"]:
            t = norm_text(v)
            counts[t] = counts.get(t, 0) + 1
        blank = counts.pop("", 0)
        order = sorted(counts, key=lambda g: (0 if g.startswith("남") else 1 if g.startswith("여") else 2, g))
        counts_text = " / ".join(f"{g} {counts[g]}명" for g in order)
        ratio_text = " : ".join(f"{g} {_pct(counts[g], total)}" for g in order)
        text = f"남녀 학생수: {counts_text} (비율 {ratio_text})"
        if blank:
            text += f" / 성별 미입력 {blank}명"
        lines.append(text)
    else:
        lines.append(f"남녀 학생수: {no_col('성별')}")

    if "구분" in cols:
        special = sum(1 for v in table["구분"] if norm_text(v) == "특수")
        lines.append(f"특수학생수: {special}명 (전체의 {_pct(special, total)})")
    else:
        lines.append(f"특수학생수: {no_col('구분')}")

    name_counts = {}
    for v in table["이름"]:
        t = norm_text(v)
        if t:
            name_counts[t] = name_counts.get(t, 0) + 1
    same_name = sum(c for c in name_counts.values() if c >= 2)
    lines.append(f"동명이인 학생수: {same_name}명 (전체의 {_pct(same_name, total)})")

    multi = None
    if "다문화" in cols:
        no_words = {"x", "n", "no", "false", "0", "아니오", "아니요", "없음", "해당없음", "해당 없음", "-", "일반"}
        multi = sum(1 for v in table["다문화"] if norm_text(v) != "" and norm_text(v).lower() not in no_words)
    elif "구분" in cols and any("다문화" in norm_text(v) for v in table["구분"]):
        multi = sum(1 for v in table["구분"] if "다문화" in norm_text(v))
    if multi is None:
        lines.append("다문화 학생수: (학생명단에 '다문화' 열이나 구분 열의 '다문화' 값이 없어 계산할 수 없습니다)")
    else:
        lines.append(f"다문화 학생수: {multi}명 (전체의 {_pct(multi, total)})")

    if "진상" in cols:
        score_counts = {s: 0 for s in range(1, 6)}
        other = 0
        for v in table["진상"]:
            x = parse_number(v)
            s = int(round(x)) if x is not None else None
            if s in score_counts:
                score_counts[s] += 1
            else:
                other += 1
        text = "진상 점수별 학생수: " + " / ".join(
            f"{s}점 {score_counts[s]}명 ({_pct(score_counts[s], total)})" for s in range(1, 6)
        )
        if other:
            text += f" / 그 외(미입력 등) {other}명 ({_pct(other, total)})"
        lines.append(text)
    else:
        lines.append(f"진상 점수별 학생수: {no_col('진상')}")

    lines.append(f"편성 반 개수: {num_classes}개 ({', '.join(class_label(c) for c in range(num_classes))})")
    lines.append(f"학생명단 파일: {student_name}")
    lines.append(f"조건 파일: {cond_name}")
    return lines


def _build_assignment_lookup(table, result, num_classes):
    assign = result.assign
    class_student_indices = [[] for _ in range(num_classes)]
    for i, c in enumerate(assign):
        class_student_indices[c].append(i)

    def sort_members(idx_list):
        return sorted(
            idx_list,
            key=lambda i: (norm_text(table.value_at(i, "이름")), sort_key_code(table.value_at(i, "고유번호"))),
        )

    sorted_classes = [sort_members(class_student_indices[c]) for c in range(num_classes)]
    assigned_class_name = [""] * len(table)
    assigned_class_no = [0] * len(table)

    for c_idx, members in enumerate(sorted_classes):
        c_label = class_label(c_idx)
        for seq_no, student_i in enumerate(members, start=1):
            assigned_class_name[student_i] = c_label
            assigned_class_no[student_i] = seq_no

    return sorted_classes, assigned_class_name, assigned_class_no


def write_result_excel(save_path, table, result, num_classes, student_name="", cond_name=""):
    class_headers, class_rows, verify_headers, verify_rows, unresolved = build_report(
        table, result, num_classes
    )
    sorted_classes, assigned_class_name, assigned_class_no = _build_assignment_lookup(
        table, result, num_classes
    )

    total_headers = [
        "고유번호", "학년", "반", "번호", "이름", "성별", "생년월일",
        "구분", "진상", "다문화", "새학년", "배정반", "배정반번호", "비고",
    ]
    total_rows = []
    for i in sorted(range(len(table)), key=lambda i: sort_key_code(table.value_at(i, "고유번호"))):
        row = [
            table.value_at(i, "고유번호"),
            table.value_at(i, "학년"),
            table.value_at(i, "현재반"),
            table.value_at(i, "현재번호"),
            table.value_at(i, "이름"),
            table.value_at(i, "성별"),
            table.value_at(i, "생년월일"),
            table.value_at(i, "구분"),
            table.value_at(i, "진상"),
            table.value_at(i, "다문화"),
            increment_grade(table.value_at(i, "학년")),
            assigned_class_name[i],
            assigned_class_no[i],
            table.value_at(i, "비고"),
        ]
        total_rows.append(row)

    wb = Workbook()

    # 1. 결과장표
    ws = wb.active
    ws.title = "결과장표"
    ws["A1"] = "반 편성 완료 장표"
    ws["A1"].font = Font(bold=True, size=13)
    summary_lines = build_summary_lines(table, num_classes, student_name, cond_name)
    for offset, line in enumerate(summary_lines):
        cell = ws.cell(row=2 + offset, column=1, value=line)
        cell.font = Font(bold=True, size=10)
    header_row = 2 + len(summary_lines) + 1

    for col_idx, h in enumerate(class_headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    for r_offset, r_vals in enumerate(class_rows):
        row_idx = header_row + 1 + r_offset
        for col_idx, val in enumerate(r_vals, start=1):
            c = ws.cell(row=row_idx, column=col_idx, value=val)
            c.alignment = Alignment(horizontal="center")
    autosize_columns(ws, start_row=header_row)

    # 2. 조건검증
    wv = wb.create_sheet("조건검증")
    for col_idx, h in enumerate(verify_headers, start=1):
        cell = wv.cell(row=1, column=col_idx, value=h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid")

    red = Font(bold=True, color="C00000")
    for r_offset, r_vals in enumerate(verify_rows):
        row_idx = 2 + r_offset
        for col_idx, val in enumerate(r_vals, start=1):
            wv.cell(row=row_idx, column=col_idx, value=val)
        judge = wv.cell(row=row_idx, column=4)
        if judge.value == "확인 필요":
            judge.font = red
        if wv.cell(row=row_idx, column=1).value == "경고":
            wv.cell(row=row_idx, column=2).font = Font(color="B45309")
        for col_idx in (2, 3):
            wv.cell(row=row_idx, column=col_idx).alignment = Alignment(wrap_text=True, vertical="top")

    wv.column_dimensions["A"].width = 8
    wv.column_dimensions["B"].width = 56
    wv.column_dimensions["C"].width = 80
    wv.column_dimensions["D"].width = 12

    # 3. 전체편성결과
    wt = wb.create_sheet("전체편성결과")
    for col_idx, h in enumerate(total_headers, start=1):
        wt.cell(row=1, column=col_idx, value=h)
    for r_offset, r_vals in enumerate(total_rows):
        row_idx = 2 + r_offset
        for col_idx, val in enumerate(r_vals, start=1):
            wt.cell(row=row_idx, column=col_idx, value=val)

    last_col = len(total_headers)
    apply_header_filter(wt, last_col, len(total_rows))
    for target_col_name in ("배정반", "배정반번호"):
        t_idx = total_headers.index(target_col_name) + 1
        wt.cell(row=1, column=t_idx).fill = PatternFill(start_color="FDE047", end_color="FDE047", fill_type="solid")
        highlight = PatternFill(start_color="FEF08A", end_color="FEF08A", fill_type="solid")
        for row_idx in range(2, len(total_rows) + 2):
            wt.cell(row=row_idx, column=t_idx).fill = highlight
    align_column_right(wt, total_headers, "고유번호")
    autosize_columns(wt)

    # 4. 각반 시트 ('가', '나', '다', ...)
    sheet_cols = [
        "고유번호", "현재반", "배정반번호", "이름", "성별",
        "생년월일", "구분", "등수", "진상", "다문화", "비고",
    ]
    for c in range(num_classes):
        members = sorted_classes[c]
        name = class_label(c)
        wc = wb.create_sheet(name)
        for col_idx, h in enumerate(sheet_cols, start=1):
            wc.cell(row=1, column=col_idx, value=h)
        for idx, student_i in enumerate(members, start=1):
            row_idx = 1 + idx
            row_vals = [
                table.value_at(student_i, "고유번호"),
                table.value_at(student_i, "현재반"),
                idx,
                table.value_at(student_i, "이름"),
                table.value_at(student_i, "성별"),
                table.value_at(student_i, "생년월일"),
                table.value_at(student_i, "구분"),
                table.value_at(student_i, "등수"),
                table.value_at(student_i, "진상"),
                table.value_at(student_i, "다문화"),
                table.value_at(student_i, "비고"),
            ]
            for col_idx, val in enumerate(row_vals, start=1):
                wc.cell(row=row_idx, column=col_idx, value=val)
        apply_header_filter(wc, len(sheet_cols), len(members))
        align_column_right(wc, sheet_cols, "고유번호")
        autosize_columns(wc)

    wb.save(save_path)
    return unresolved


# ──────────────────────────────────────────────────────────────
# HWPX 아웃풋 생성 (한컴오피스 미설치 환경 지원 - 순수 표준 라이브러리)
# ──────────────────────────────────────────────────────────────
def _hwpx_lineseg_xml(vertsize: int = 950, width: int = 40000) -> str:
    baseline = int(vertsize * 0.85)
    spacing = int(vertsize * 0.2)
    return (
        "<hp:linesegarray>"
        f'<hp:lineseg textpos="0" vertpos="0" vertsize="{vertsize}" textheight="{vertsize}" '
        f'baseline="{baseline}" spacing="{spacing}" horzpos="0" horzsize="{width}" flags="393216"/>'
        "</hp:linesegarray>"
    )


def _hwpx_para_xml(
    text: str,
    char_pr_id: int = 0,
    para_pr_id: int = 0,
    page_break: int = 0,
    para_id: int = 0,
) -> str:
    escaped = html.escape(text, quote=False)
    vertsize = 1400 if char_pr_id == 2 else 950
    return (
        f'<hp:p id="{para_id}" paraPrIDRef="{para_pr_id}" styleIDRef="0" '
        f'pageBreak="{page_break}" columnBreak="0" merged="0">'
        f'<hp:run charPrIDRef="{char_pr_id}"><hp:t>{escaped}</hp:t></hp:run>'
        f"{_hwpx_lineseg_xml(vertsize=vertsize, width=51024)}"
        "</hp:p>"
    )


def _hwpx_tc_xml(
    text: str,
    col_addr: int,
    row_addr: int,
    width: int,
    height: int,
    border_fill_id: int,
    char_pr_id: int = 0,
    para_pr_id: int = 1,
    col_span: int = 1,
    row_span: int = 1,
    is_hdr: bool = False,
    para_id: int = 2147483648,
) -> str:
    escaped = html.escape(str(text), quote=False)
    vertsize = 950
    inner_w = max(1000, width - 282)
    return (
        f'<hp:tc name="" header="{"1" if is_hdr else "0"}" hasMargin="0" '
        f'protect="0" editable="0" dirty="0" borderFillIDRef="{border_fill_id}">'
        '<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" '
        'linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" '
        'hasTextRef="0" hasNumRef="0">'
        f'<hp:p id="{para_id}" paraPrIDRef="{para_pr_id}" styleIDRef="0" '
        'pageBreak="0" columnBreak="0" merged="0">'
        f'<hp:run charPrIDRef="{char_pr_id}"><hp:t>{escaped}</hp:t></hp:run>'
        f"{_hwpx_lineseg_xml(vertsize=vertsize, width=inner_w)}"
        "</hp:p>"
        "</hp:subList>"
        f'<hp:cellAddr colAddr="{col_addr}" rowAddr="{row_addr}"/>'
        f'<hp:cellSpan colSpan="{col_span}" rowSpan="{row_span}"/>'
        f'<hp:cellSz width="{width}" height="{height}"/>'
        '<hp:cellMargin left="141" right="141" top="141" bottom="141"/>'
        "</hp:tc>"
    )


def _hwpx_roster_table_xml(
    student_rows: list[list[str]],
    col_widths_hwpunit: list[int],
    table_id: int = 1001,
    row_height: int = 1850,
    para_id: int = 10,
    group_by: str = "current",
) -> str:
    col_cnt = 10
    total_width = sum(col_widths_hwpunit)
    hdr_height = row_height
    total_rows = 2 + len(student_rows)
    total_height = total_rows * row_height
    tr_list = []

    top_group_label = "이전학적" if group_by == "assigned" else "진급학적"

    r0_specs = [
        ("학년", 0, col_widths_hwpunit[0], hdr_height * 2, 1, 2),
        ("반", 1, col_widths_hwpunit[1], hdr_height * 2, 1, 2),
        ("번호", 2, col_widths_hwpunit[2], hdr_height * 2, 1, 2),
        ("성명", 3, col_widths_hwpunit[3], hdr_height * 2, 1, 2),
        ("성별", 4, col_widths_hwpunit[4], hdr_height * 2, 1, 2),
        ("생년월일", 5, col_widths_hwpunit[5], hdr_height * 2, 1, 2),
        (top_group_label, 6, col_widths_hwpunit[6] + col_widths_hwpunit[7] + col_widths_hwpunit[8], hdr_height, 3, 1),
        ("비고", 9, col_widths_hwpunit[9], hdr_height * 2, 1, 2),
    ]
    r0_cells = [
        _hwpx_tc_xml(
            lbl, c_addr, 0, w, h,
            col_span=c_span, row_span=r_span,
            is_hdr=True, border_fill_id=19, char_pr_id=6,
        )
        for lbl, c_addr, w, h, c_span, r_span in r0_specs
    ]
    tr_list.append(f'<hp:tr>{"".join(r0_cells)}</hp:tr>')

    r1_cells = [
        _hwpx_tc_xml(
            sub_lbl, 6 + offset, 1, col_widths_hwpunit[6 + offset], hdr_height,
            is_hdr=True, border_fill_id=19, char_pr_id=6,
        )
        for offset, sub_lbl in enumerate(["학년", "반", "번호"])
    ]
    tr_list.append(f'<hp:tr>{"".join(r1_cells)}</hp:tr>')

    for s_idx, s_row in enumerate(student_rows):
        r_addr = 2 + s_idx
        cells = [
            _hwpx_tc_xml(
                s_row[c_idx] if c_idx < len(s_row) else "",
                c_idx, r_addr, col_widths_hwpunit[c_idx], row_height,
                is_hdr=False, border_fill_id=4, char_pr_id=0,
            )
            for c_idx in range(col_cnt)
        ]
        tr_list.append(f'<hp:tr>{"".join(cells)}</hp:tr>')

    return (
        f'<hp:p id="{para_id}" paraPrIDRef="1" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        f'<hp:run charPrIDRef="0">'
        f'<hp:tbl id="{table_id}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" '
        f'textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" '
        f'rowCnt="{total_rows}" colCnt="{col_cnt}" cellSpacing="0" borderFillIDRef="4" noAdjust="0">'
        f'<hp:sz width="{total_width}" widthRelTo="ABSOLUTE" height="{total_height}" heightRelTo="ABSOLUTE" protect="0"/>'
        f'<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" '
        f'holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" '
        f'horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
        f'<hp:outMargin left="0" right="0" top="120" bottom="120"/>'
        f'<hp:inMargin left="80" right="80" top="40" bottom="40"/>'
        f'{"".join(tr_list)}'
        f'</hp:tbl>'
        f'</hp:run>'
        f'<hp:linesegarray>'
        f'<hp:lineseg textpos="0" vertpos="0" vertsize="{total_height}" textheight="{total_height}" '
        f'baseline="{int(total_height * 0.85)}" spacing="200" horzpos="0" horzsize="{total_width}" flags="393216"/>'
        f'</hp:linesegarray>'
        f'</hp:p>'
    )


def _hwpx_summary_table_xml(
    class_blocks: list[tuple[str, dict[int, dict[str, int]], bool]],
    col_widths_hwpunit: list[int],
    table_id: int = 2001,
    row_height: int = 1450,
    para_id: int = 500,
    bold_char_pr_id: int = 6,
    total_border_fill_id: int = 4,
) -> str:
    grades = [1, 2, 3, 4, 5, 6]
    col_cnt = 9
    total_width = sum(col_widths_hwpunit)
    total_rows = 1 + len(class_blocks) * 3
    total_height = total_rows * row_height
    tr_list = []

    hdr_labels = ["반", ""] + [f"{g}학년" for g in grades] + ["총계"]
    hdr_cells = [
        _hwpx_tc_xml(
            lbl, c_idx, 0, col_widths_hwpunit[c_idx], row_height,
            is_hdr=True, border_fill_id=19, char_pr_id=bold_char_pr_id,
        )
        for c_idx, lbl in enumerate(hdr_labels)
    ]
    tr_list.append(f'<hp:tr>{"".join(hdr_cells)}</hp:tr>')

    cur_row = 1
    for idx_b, (label_text, by_grade, is_total_row) in enumerate(class_blocks):
        is_final_total = bool(is_total_row) or (
            idx_b == len(class_blocks) - 1 and label_text.strip() == "계"
        )
        cell_bf_id = total_border_fill_id if is_final_total else 4
        c_pr_id = bold_char_pr_id if is_final_total else 0

        genders = [("남", "m"), ("여", "f"), ("계", "t")]
        for g_idx, (g_kor, g_key) in enumerate(genders):
            cells = []
            if g_idx == 0:
                cells.append(
                    _hwpx_tc_xml(
                        label_text, 0, cur_row, col_widths_hwpunit[0], row_height * 3,
                        row_span=3, is_hdr=is_final_total, border_fill_id=cell_bf_id,
                        char_pr_id=c_pr_id,
                    )
                )
            cells.append(
                _hwpx_tc_xml(
                    g_kor, 1, cur_row, col_widths_hwpunit[1], row_height,
                    is_hdr=is_final_total, border_fill_id=cell_bf_id,
                    char_pr_id=c_pr_id,
                )
            )
            for idx_g, g_num in enumerate(grades):
                c_addr = 2 + idx_g
                cnt = by_grade.get(g_num, {}).get(g_key, 0)
                cell_txt = str(cnt) if cnt > 0 else "."
                cells.append(
                    _hwpx_tc_xml(
                        cell_txt, c_addr, cur_row, col_widths_hwpunit[c_addr], row_height,
                        is_hdr=is_final_total, border_fill_id=cell_bf_id,
                        char_pr_id=c_pr_id,
                    )
                )
            cells.append(
                _hwpx_tc_xml(
                    "", 8, cur_row, col_widths_hwpunit[8], row_height,
                    is_hdr=is_final_total, border_fill_id=cell_bf_id,
                    char_pr_id=c_pr_id,
                )
            )
            tr_list.append(f'<hp:tr>{"".join(cells)}</hp:tr>')
            cur_row += 1

    return (
        f'<hp:p id="{para_id}" paraPrIDRef="1" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        f'<hp:run charPrIDRef="0">'
        f'<hp:tbl id="{table_id}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" '
        f'textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" '
        f'rowCnt="{total_rows}" colCnt="{col_cnt}" cellSpacing="0" borderFillIDRef="4" noAdjust="0">'
        f'<hp:sz width="{total_width}" widthRelTo="ABSOLUTE" height="{total_height}" heightRelTo="ABSOLUTE" protect="0"/>'
        f'<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" '
        f'holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" '
        f'horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
        f'<hp:outMargin left="0" right="0" top="120" bottom="120"/>'
        f'<hp:inMargin left="80" right="80" top="40" bottom="40"/>'
        f'{"".join(tr_list)}'
        f'</hp:tbl>'
        f'</hp:run>'
        f'<hp:linesegarray>'
        f'<hp:lineseg textpos="0" vertpos="0" vertsize="{total_height}" textheight="{total_height}" '
        f'baseline="{int(total_height * 0.85)}" spacing="200" horzpos="0" horzsize="{total_width}" flags="393216"/>'
        f'</hp:linesegarray>'
        f'</hp:p>'
    )


def _classify_gender(raw_gender: str) -> str:
    g = norm_text(raw_gender)
    if g.startswith("남") or g.upper() in ("M", "MALE"):
        return "남"
    if g.startswith("여") or g.upper() in ("F", "FEMALE"):
        return "여"
    return ""


def _parse_grade_num(raw_grade: str) -> int | None:
    num = parse_number(raw_grade)
    if num is None:
        return None
    val = int(round(num))
    return val if 1 <= val <= 6 else None


def _get_template_sec_open_tag(template_path: str) -> str:
    with zipfile.ZipFile(template_path, "r") as zin:
        sec0_text = zin.read("Contents/section0.xml").decode("utf-8")
    m = re.search(r"<hs:sec\b[^>]*>", sec0_text)
    if not m:
        raise ValueError("템플릿 section0.xml에서 <hs:sec> 태그를 찾지 못했습니다.")
    return m.group(0)


def _build_hwpx_section0_xml(
    table: StudentTable,
    result: AssignmentResult,
    num_classes: int,
    template_path: str | None = None,
    group_by: str = "current",
) -> bytes:
    tpl_path = template_path or _resolve_hwpx_template_path()
    sec_open_tag = _get_template_sec_open_tag(tpl_path)

    _, assigned_class_name, assigned_class_no = _build_assignment_lookup(
        table, result, num_classes
    )

    roster_widths = [3200, 3200, 3200, 5200, 3200, 6800, 3400, 3400, 3400, 10788]

    class_groups: dict[str, list[int]] = {}
    if group_by == "assigned":
        for i in range(len(table)):
            c_key = assigned_class_name[i] or "미지정"
            class_groups.setdefault(c_key, []).append(i)

        assigned_order = {class_label(c): c for c in range(num_classes)}
        sorted_group_keys = sorted(
            class_groups.keys(),
            key=lambda lbl: (0, assigned_order[lbl], lbl) if lbl in assigned_order else (1, 0, lbl),
        )
    else:
        has_current_class = table.has_col("현재반") and any(
            norm_text(table.value_at(i, "현재반")) != "" for i in range(len(table))
        )
        for i in range(len(table)):
            if has_current_class:
                c_key = norm_text(table.value_at(i, "현재반")) or "미지정"
            else:
                c_key = assigned_class_name[i] or "미지정"
            class_groups.setdefault(c_key, []).append(i)

        def _class_sort_key(label: str):
            num = parse_number(label)
            if num is not None and re.fullmatch(r"\d+\s*반?", label):
                return (0, int(num), label)
            return (1, 0, label)

        sorted_group_keys = sorted(class_groups.keys(), key=_class_sort_key)

    summary_class_labels = [class_label(c) for c in range(num_classes)]
    per_class_grade_gender: dict[str, dict[int, dict[str, int]]] = {
        lbl: {g: {"m": 0, "f": 0, "t": 0} for g in range(1, 7)}
        for lbl in summary_class_labels
    }
    total_grade_gender: dict[int, dict[str, int]] = {
        g: {"m": 0, "f": 0, "t": 0} for g in range(1, 7)
    }

    for i in range(len(table)):
        c_lbl = assigned_class_name[i]
        if c_lbl not in per_class_grade_gender:
            per_class_grade_gender[c_lbl] = {g: {"m": 0, "f": 0, "t": 0} for g in range(1, 7)}
            summary_class_labels.append(c_lbl)
        next_grade_str = increment_grade(table.value_at(i, "학년"))
        g_num = _parse_grade_num(next_grade_str)
        if g_num is None:
            continue
        g_kind = _classify_gender(table.value_at(i, "성별"))
        per_class_grade_gender[c_lbl][g_num]["t"] += 1
        total_grade_gender[g_num]["t"] += 1
        if g_kind == "남":
            per_class_grade_gender[c_lbl][g_num]["m"] += 1
            total_grade_gender[g_num]["m"] += 1
        elif g_kind == "여":
            per_class_grade_gender[c_lbl][g_num]["f"] += 1
            total_grade_gender[g_num]["f"] += 1

    all_summary_blocks: list[tuple[str, dict[int, dict[str, int]], bool]] = [
        (lbl, per_class_grade_gender[lbl], False) for lbl in summary_class_labels
    ]
    all_summary_blocks.append(("계", total_grade_gender, True))
    summary_widths = [6800, 4200, 5312, 5312, 5312, 5312, 5312, 5312, 6128]

    sec_pr = (
        '<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="0">'
        '<hp:secPr id="" textDirection="HORIZONTAL" spaceColumns="1134" tabStop="8000" '
        'outlineShapeIDRef="0" memoShapeIDRef="0" textVerticalWidthHead="0" masterPageCnt="0">'
        '<hp:grid lineGrid="0" charGrid="0" wonggojiFormat="0"/>'
        '<hp:startNum pageStartsOn="BOTH" page="0" pic="0" tbl="0" equation="0"/>'
        '<hp:visibility hideFirstHeader="0" hideFirstFooter="0" hideFirstMasterPage="0" '
        'border="SHOW_ALL" fill="SHOW_ALL" hideFirstPageNum="0" hideFirstEmptyLine="0" showLineNumber="0"/>'
        '<hp:lineNumberShape restartType="0" countBy="0" distance="0" startNumber="0"/>'
        '<hp:pagePr landscape="WIDELY" width="59528" height="84188" gutterType="LEFT_ONLY">'
        '<hp:margin header="0" footer="0" gutter="0" left="4252" right="4252" top="4252" bottom="4252"/>'
        "</hp:pagePr>"
        "<hp:footNotePr>"
        '<hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar=")" supscript="0"/>'
        '<hp:noteLine length="-1" type="SOLID" width="0.12 mm" color="#000000"/>'
        '<hp:noteSpacing betweenNotes="283" belowLine="567" aboveLine="850"/>'
        '<hp:numbering type="CONTINUOUS" newNum="1"/>'
        '<hp:placement place="EACH_COLUMN" beneathText="0"/>'
        "</hp:footNotePr>"
        "<hp:endNotePr>"
        '<hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar=")" supscript="0"/>'
        '<hp:noteLine length="-1" type="SOLID" width="0.12 mm" color="#000000"/>'
        '<hp:noteSpacing betweenNotes="0" belowLine="567" aboveLine="850"/>'
        '<hp:numbering type="CONTINUOUS" newNum="1"/>'
        '<hp:placement place="END_OF_DOCUMENT" beneathText="0"/>'
        "</hp:endNotePr>"
        '<hp:pageBorderFill type="BOTH" borderFillIDRef="1" textBorder="PAPER" headerInside="0" footerInside="0" fillArea="PAPER">'
        '<hp:offset left="1417" right="1417" top="1417" bottom="1417"/>'
        "</hp:pageBorderFill>"
        "</hp:secPr>"
        "</hp:run>"
        "</hp:p>"
    )

    body_parts = [sec_pr]
    para_id_counter = 1
    tbl_id_counter = 1001

    for c_idx, c_key in enumerate(sorted_group_keys):
        if group_by == "assigned":
            members = sorted(
                class_groups[c_key],
                key=lambda idx: (assigned_class_no[idx], sort_key_code(table.value_at(idx, "고유번호"))),
            )
            student_rows = [
                [
                    increment_grade(table.value_at(idx, "학년")),
                    assigned_class_name[idx],
                    str(assigned_class_no[idx]),
                    norm_text(table.value_at(idx, "이름")),
                    norm_text(table.value_at(idx, "성별")),
                    norm_text(table.value_at(idx, "생년월일")),
                    norm_text(table.value_at(idx, "학년")),
                    norm_text(table.value_at(idx, "현재반")),
                    norm_text(table.value_at(idx, "현재번호")),
                    norm_text(table.value_at(idx, "비고")),
                ]
                for idx in members
            ]
        else:
            members = sorted(
                class_groups[c_key],
                key=lambda idx: sort_key_code(table.value_at(idx, "고유번호")),
            )
            student_rows = [
                [
                    norm_text(table.value_at(idx, "학년")),
                    norm_text(table.value_at(idx, "현재반")),
                    norm_text(table.value_at(idx, "현재번호")),
                    norm_text(table.value_at(idx, "이름")),
                    norm_text(table.value_at(idx, "성별")),
                    norm_text(table.value_at(idx, "생년월일")),
                    increment_grade(table.value_at(idx, "학년")),
                    assigned_class_name[idx],
                    str(assigned_class_no[idx]),
                    norm_text(table.value_at(idx, "비고")),
                ]
                for idx in members
            ]

        body_parts.append(
            _hwpx_para_xml(
                f"{c_key} 반편성 명단",
                char_pr_id=3,
                para_pr_id=0,
                page_break=1 if c_idx > 0 else 0,
                para_id=para_id_counter,
            )
        )
        para_id_counter += 1

        body_parts.append(
            _hwpx_roster_table_xml(
                student_rows,
                roster_widths,
                table_id=tbl_id_counter,
                row_height=1850,
                para_id=para_id_counter,
                group_by=group_by,
            )
        )
        para_id_counter += 1
        tbl_id_counter += 1

    chunk_size = 12
    summary_chunks = [
        all_summary_blocks[i : i + chunk_size]
        for i in range(0, len(all_summary_blocks), chunk_size)
    ]
    summary_tbl_id = 2001

    for chunk_idx, chunk in enumerate(summary_chunks):
        if chunk_idx == 0:
            body_parts.append(
                _hwpx_para_xml(
                    "",
                    char_pr_id=0,
                    para_pr_id=0,
                    page_break=1 if sorted_group_keys else 0,
                    para_id=para_id_counter,
                )
            )
            para_id_counter += 1
            body_parts.append(
                _hwpx_para_xml(
                    "학년학급 배정예정 학생수",
                    char_pr_id=3,
                    para_pr_id=1,
                    page_break=0,
                    para_id=para_id_counter,
                )
            )
            para_id_counter += 1
        else:
            body_parts.append(
                _hwpx_para_xml(
                    "",
                    char_pr_id=0,
                    para_pr_id=0,
                    page_break=1,
                    para_id=para_id_counter,
                )
            )
            para_id_counter += 1

        body_parts.append(
            _hwpx_summary_table_xml(
                chunk,
                summary_widths,
                table_id=summary_tbl_id,
                row_height=1450,
                para_id=para_id_counter,
                bold_char_pr_id=6,
                total_border_fill_id=23,
            )
        )
        para_id_counter += 1
        summary_tbl_id += 1

    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>{sec_open_tag}{"".join(body_parts)}</hs:sec>'.encode("utf-8")


def _build_minimal_empty_section_xml(sec_open_tag: str) -> bytes:
    empty_p = (
        '<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="0"><hp:t></hp:t></hp:run>'
        "</hp:p>"
    )
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>{sec_open_tag}{empty_p}</hs:sec>'.encode(
        "utf-8"
    )


def _is_extra_section_entry(filename: str) -> bool:
    m = re.fullmatch(r"Contents/section(\d+)\.xml", filename)
    return bool(m and int(m.group(1)) >= 1)


def write_result_hwpx(
    save_path: str,
    table: StudentTable,
    result: AssignmentResult,
    num_classes: int,
    template_path: str | None = None,
    group_by: str = "current",
):
    tpl_path = template_path or _resolve_hwpx_template_path()
    sec_open_tag = _get_template_sec_open_tag(tpl_path)
    section0_bytes = _build_hwpx_section0_xml(
        table, result, num_classes, template_path=tpl_path, group_by=group_by
    )
    empty_section_bytes = _build_minimal_empty_section_xml(sec_open_tag)

    with zipfile.ZipFile(tpl_path, "r") as zin, zipfile.ZipFile(
        save_path, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            if item.filename == "Contents/section0.xml":
                data = section0_bytes
            elif _is_extra_section_entry(item.filename):
                data = empty_section_bytes
            else:
                data = zin.read(item.filename)

            compress_type = (
                zipfile.ZIP_STORED if item.filename == "mimetype" else zipfile.ZIP_DEFLATED
            )
            zout.writestr(item.filename, data, compress_type=compress_type)


# ──────────────────────────────────────────────────────────────
# 파일 잠금 확인
# ──────────────────────────────────────────────────────────────
LOCKED_MSG = (
    "저장하려는 파일이 엑셀이나 다른 프로그램에서 열려 있습니다.\n\n{name}\n\n"
    "파일을 닫은 뒤 [다시 시도]를 눌러 주세요."
)


def is_file_locked(path):
    if not os.path.exists(path):
        return False
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


# ──────────────────────────────────────────────────────────────
# 화면
# ──────────────────────────────────────────────────────────────
class ClassAssignmentApp:

    def __init__(self, root):
        self.root = root
        self.root.title("학급 반 편성 매니저")
        self.root.geometry("720x540")
        self.root.minsize(680, 480)
        self.root.configure(bg="#F3F5F8")

        self.student_file_path = tk.StringVar()
        self.basic_cond_path = tk.StringVar()
        self.class_count_var = tk.StringVar(value="6")
        self.neis_easyedu_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="파일과 편성 반 개수를 확인한 뒤 실행해 주세요.")
        self.msg_queue = queue.Queue()
        self.retry_event = threading.Event()
        self.retry_answer = False

        self.setup_styles()
        self.load_saved_config()
        self.create_widgets()

    def setup_styles(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass
        style.configure("App.TFrame", background="#F3F5F8")
        style.configure("Card.TFrame", background="#FFFFFF", relief="solid", borderwidth=1)
        style.configure("Title.TLabel", background="#F3F5F8", foreground="#111827", font=("맑은 고딕", 16, "bold"))
        style.configure("Section.TLabel", background="#FFFFFF", foreground="#1F2937", font=("맑은 고딕", 10, "bold"))
        style.configure("Field.TLabel", background="#FFFFFF", foreground="#374151", font=("맑은 고딕", 10))
        style.configure("Status.TLabel", background="#F3F5F8", foreground="#4B5563", font=("맑은 고딕", 9))
        style.configure("Browse.TButton", font=("맑은 고딕", 9))

    def _reg_read(self, key, name, default=""):
        try:
            val, _ = winreg.QueryValueEx(key, name)
            return str(val) if val is not None else default
        except OSError:
            return default

    def load_saved_config(self):
        if winreg is None:
            return
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, REG_PATH, 0, winreg.KEY_READ) as key:
                s_path = self._reg_read(key, "student_file", "")
                b_path = self._reg_read(key, "basic_cond_file", "")
                c_cnt = self._reg_read(key, "class_count", "6").strip()
                easyedu = self._reg_read(key, "easyedu", "0").strip()
            if s_path and os.path.isfile(s_path):
                self.student_file_path.set(os.path.normpath(s_path))
            if b_path and os.path.isfile(b_path) and b_path.lower().endswith((".xlsx", ".xlsm")):
                self.basic_cond_path.set(os.path.normpath(b_path))
            if c_cnt.isdigit() and int(c_cnt) > 0:
                self.class_count_var.set(c_cnt)
            self.neis_easyedu_var.set(easyedu in ("1", "true", "True"))
        except Exception:
            pass

    def save_config(self):
        if winreg is None:
            return
        try:
            with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, REG_PATH, 0, winreg.KEY_SET_VALUE) as key:
                for name, val in [
                    ("student_file", self.student_file_path.get().strip()),
                    ("basic_cond_file", self.basic_cond_path.get().strip()),
                    ("class_count", self.class_count_var.get().strip()),
                    ("easyedu", "1" if self.neis_easyedu_var.get() else "0"),
                ]:
                    winreg.SetValueEx(key, name, 0, winreg.REG_SZ, val)
        except Exception:
            pass

    def create_widgets(self):
        outer = ttk.Frame(self.root, style="App.TFrame", padding=(22, 18))
        outer.pack(fill="both", expand=True)

        ttk.Label(outer, text="학급 반 편성 매니저", style="Title.TLabel").pack(anchor="w")
        card = ttk.Frame(outer, style="Card.TFrame", padding=(18, 14))
        card.pack(fill="x", pady=(8, 0))
        card.columnconfigure(1, weight=1)

        ttk.Label(card, text="입력 파일 설정", style="Section.TLabel").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 8)
        )
        self.create_file_row(card, "학생명단 (엑셀)", self.student_file_path, 1,
                             [("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")])
        self.create_file_row(card, "조건파일 (엑셀)", self.basic_cond_path, 2,
                             [("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")])

        ttk.Separator(card, orient="horizontal").grid(row=3, column=0, columnspan=3, sticky="ew", pady=(8, 10))

        ttk.Label(card, text="편성 반 개수", style="Field.TLabel").grid(row=4, column=0, sticky="w", pady=4)
        count_box = tk.Frame(card, bg="#FFFFFF")
        count_box.grid(row=4, column=1, columnspan=2, sticky="w", pady=4)
        tk.Entry(
            count_box, textvariable=self.class_count_var, width=8, font=("맑은 고딕", 10, "bold"),
            justify="center", relief="solid", bd=1, bg="#F9FAFB", fg="#111827",
        ).pack(side="left")
        tk.Label(count_box, text="개 반", bg="#FFFFFF", fg="#374151", font=("맑은 고딕", 9)).pack(
            side="left", padx=(6, 0)
        )

        easyedu_chk = tk.Checkbutton(
            card,
            text="이지에듀형식 출력 (hwpx 파일 추가 생성)",
            variable=self.neis_easyedu_var,
            bg="#FFFFFF",
            fg="#1F2937",
            activebackground="#FFFFFF",
            selectcolor="#FFFFFF",
            font=("맑은 고딕", 10, "bold"),
        )
        easyedu_chk.grid(row=5, column=0, columnspan=3, sticky="w", pady=(8, 2))

        self.run_btn = tk.Button(
            outer, text="반 편성 실행 및 저장", command=self.run_assignment,
            bg="#2563EB", activebackground="#1D4ED8", fg="white", activeforeground="white",
            font=("맑은 고딕", 11, "bold"), relief="flat", bd=0, pady=11, cursor="hand2",
        )
        self.run_btn.pack(fill="x", pady=(14, 8))

        self.progress = ttk.Progressbar(outer, mode="determinate", maximum=100)
        self.progress.pack(fill="x", pady=(0, 6))
        ttk.Label(outer, textvariable=self.status_var, style="Status.TLabel", wraplength=660).pack(anchor="w")

        footer_box = tk.Frame(outer, bg="#F3F5F8")
        footer_box.pack(side="bottom", fill="x", pady=(8, 0))

        tk.Label(
            footer_box,
            text=f"개발자 : {DEVELOPER} | 버전 : v{VERSION}",
            bg="#F3F5F8",
            fg="#6B7280",
            font=("맑은 고딕", 9),
        ).pack(anchor="e", pady=0)

    def create_file_row(self, parent, label_text, path_var, row_idx, filetypes):
        ttk.Label(parent, text=label_text, style="Field.TLabel").grid(
            row=row_idx, column=0, sticky="w", pady=5, padx=(0, 12)
        )
        entry = tk.Entry(
            parent, textvariable=path_var, state="readonly", readonlybackground="#F9FAFB",
            fg="#111827", relief="solid", bd=1, font=("맑은 고딕", 9),
        )
        entry.grid(row=row_idx, column=1, sticky="ew", pady=5, padx=(0, 8), ipady=3)
        ttk.Button(
            parent, text="파일 찾기", style="Browse.TButton",
            command=lambda: self.browse_file(path_var, filetypes), width=18,
        ).grid(row=row_idx, column=2, pady=5)

    def browse_file(self, path_var, filetypes):
        initial_dir = os.path.dirname(path_var.get()) if path_var.get() else os.getcwd()
        file_path = filedialog.askopenfilename(title="파일 선택", initialdir=initial_dir, filetypes=filetypes)
        if file_path:
            path_var.set(os.path.normpath(file_path))
            self.save_config()

    def _build_output_paths(self, student_file_path: str, make_hwpx: bool):
        base_dir = os.path.dirname(student_file_path) if student_file_path else os.getcwd()
        out_dir = os.path.join(base_dir, "결과")
        excel_path = os.path.join(out_dir, "반배치_결과.xlsx")
        hwpx_paths = None
        if make_hwpx:
            hwpx_paths = {
                "current": os.path.join(out_dir, "반배치_결과_현재반_기준.hwpx"),
                "assigned": os.path.join(out_dir, "반배치_결과_진급반_기준.hwpx"),
            }
        return out_dir, excel_path, hwpx_paths

    def run_assignment(self):
        s_path = self.student_file_path.get().strip()
        b_path = self.basic_cond_path.get().strip()
        make_hwpx = self.neis_easyedu_var.get()

        if not s_path or not b_path:
            messagebox.showwarning("입력 오류", "학생명단과 조건 파일을 모두 선택해 주세요.")
            return
        if b_path.lower().endswith((".txt", ".csv")):
            messagebox.showwarning(
                "조건 파일 형식 안내",
                "조건은 엑셀 파일(기본조건 시트)로 입력합니다.\n엑셀 조건 파일을 선택해 주세요.",
            )
            return
        try:
            num_classes = int(self.class_count_var.get().strip())
            if num_classes <= 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("입력 오류", "편성 반 개수는 1 이상의 숫자로 입력해 주세요.")
            return

        out_dir, save_path, hwpx_paths = self._build_output_paths(s_path, make_hwpx)

        while is_file_locked(save_path):
            if not messagebox.askretrycancel(
                "파일이 열려 있습니다", LOCKED_MSG.format(name=os.path.basename(save_path))
            ):
                return

        if hwpx_paths:
            for h_path in hwpx_paths.values():
                while is_file_locked(h_path):
                    if not messagebox.askretrycancel(
                        "파일이 열려 있습니다", LOCKED_MSG.format(name=os.path.basename(h_path))
                    ):
                        return

        self.save_config()
        self.run_btn.config(state="disabled")
        self.progress["value"] = 0
        self.status_var.set("데이터를 불러오고 반 편성을 계산하는 중입니다...")
        self.msg_queue = queue.Queue()
        threading.Thread(
            target=self._worker,
            args=(s_path, b_path, num_classes, out_dir, save_path, hwpx_paths),
            daemon=True,
        ).start()
        self.root.after(100, self._poll)

    def _worker(self, s_path, b_path, num_classes, out_dir, save_path, hwpx_paths):
        q = self.msg_queue
        try:
            os.makedirs(out_dir, exist_ok=True)

            table = load_student_table(s_path)
            for col in ("고유번호", "이름"):
                if col not in table.columns:
                    raise ConditionError([f"학생명단 엑셀에 '{col}' 열이 없습니다."])

            specs = read_condition_workbook(b_path)
            avoid_entries, together_entries = load_pair_sheets_from_roster(s_path)

            result = assign_classes(
                table, specs, avoid_entries, num_classes,
                progress=lambda f: q.put(("progress", f)),
                together_entries=together_entries,
            )
            q.put(("status", "결과 엑셀 파일을 만드는 중입니다..."))
            while True:
                try:
                    unresolved = write_result_excel(
                        save_path, table, result, num_classes,
                        os.path.basename(s_path), os.path.basename(b_path),
                    )
                    break
                except PermissionError:
                    self.retry_event.clear()
                    q.put(("locked", save_path))
                    self.retry_event.wait()
                    if not self.retry_answer:
                        q.put(("cancelled",))
                        return

            saved_hwpx_list = []
            if hwpx_paths:
                for mode, label in (("current", "현재반 기준"), ("assigned", "진급반 기준")):
                    h_path = hwpx_paths[mode]
                    q.put(("status", f"이지에듀 HWPX 파일({label})을 만드는 중입니다..."))
                    while True:
                        try:
                            write_result_hwpx(
                                h_path, table, result, num_classes, group_by=mode
                            )
                            saved_hwpx_list.append(h_path)
                            break
                        except PermissionError:
                            self.retry_event.clear()
                            q.put(("locked", h_path))
                            self.retry_event.wait()
                            if not self.retry_answer:
                                q.put(("cancelled",))
                                return

            q.put(("done", save_path, saved_hwpx_list, len(result.warnings), len(unresolved)))
        except ConditionError as e:
            q.put(("cond_error", e.messages))
        except Exception as e:
            q.put(("error", str(e)))

    def _poll(self):
        finished = False
        try:
            while True:
                msg = self.msg_queue.get_nowait()
                kind = msg[0]
                if kind == "progress":
                    self.progress["value"] = msg[1] * 100
                    self.status_var.set(f"반 편성을 계산하는 중입니다... {int(msg[1] * 100)}%")
                elif kind == "status":
                    self.status_var.set(msg[1])
                elif kind == "done":
                    _, path, hwpx_list, warn_cnt, unresolved_cnt = msg
                    self.progress["value"] = 100
                    norm_file_path = os.path.normpath(path)
                    out_dir_path = os.path.normpath(os.path.dirname(norm_file_path))

                    saved_files = [os.path.basename(norm_file_path)]
                    if hwpx_list:
                        saved_files.extend(os.path.basename(os.path.normpath(p)) for p in hwpx_list)

                    lines = [f"저장 완료 : {out_dir_path}"]
                    lines.extend(f"  - {name}" for name in saved_files)
                    text = "\n".join(lines)

                    if warn_cnt or unresolved_cnt:
                        text += f"\n  (경고 {warn_cnt}건, 기피 충돌 {unresolved_cnt}건 → '조건검증' 시트 확인)"

                    self.status_var.set(text)
                    self.save_config()
                    finished = True
                elif kind == "locked":
                    self.status_var.set("저장하려는 파일이 열려 있습니다. 파일을 닫아 주세요.")
                    self.retry_answer = messagebox.askretrycancel(
                        "파일이 열려 있습니다", LOCKED_MSG.format(name=os.path.basename(msg[1]))
                    )
                    self.retry_event.set()
                elif kind == "cancelled":
                    self.status_var.set("저장을 취소했습니다.")
                    finished = True
                elif kind == "cond_error":
                    lines = msg[1]
                    shown = "\n".join(lines[:15])
                    if len(lines) > 15:
                        shown += f"\n... 외 {len(lines) - 15}건"
                    self.status_var.set("조건 입력을 확인해 주세요.")
                    messagebox.showerror("입력 확인 필요", shown)
                    finished = True
                elif kind == "error":
                    self.status_var.set("오류가 발생했습니다.")
                    messagebox.showerror("오류 발생", f"처리 중 오류가 발생했습니다:\n{msg[1]}")
                    finished = True
        except queue.Empty:
            pass
        if finished:
            self.run_btn.config(state="normal")
        else:
            self.root.after(100, self._poll)


if __name__ == "__main__":
    root = tk.Tk()
    app = ClassAssignmentApp(root)
    root.mainloop()
