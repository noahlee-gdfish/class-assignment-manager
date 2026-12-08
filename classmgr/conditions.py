"""기본조건·기피관계·강제합반 엑셀 읽기 (형식 검사)"""

import os
from dataclasses import dataclass
from openpyxl import load_workbook

from .constants import IMPORTANCE_WEIGHT, OP_ALIASES, OP_TO_LABEL, RULE_TYPES, SHEET_AVOID, SHEET_RULES, SHEET_TOGETHER, TYPES_NEED_EXTRA, TYPES_NEED_OP, TYPES_NEED_VALUE
from .errors import ConditionError
from .utils import norm_header, norm_text, parse_number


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


_RULE_COLUMNS = ["사용", "조건유형", "대상열", "비교", "기준값", "줄일인원", "중요도"]


def _check_condition_extension(path):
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


def _get_rule_sheet(wb):
    if SHEET_RULES in wb.sheetnames:
        return wb[SHEET_RULES]
    if "조건" in wb.sheetnames:
        return wb["조건"]
    raise ConditionError([f"'{SHEET_RULES}' 시트를 찾을 수 없습니다. 조건 양식을 사용했는지 확인해 주세요."])


def _find_rule_header(ws):
    """머리글 행 번호와 {정규화된 머리글: 열 번호} 를 돌려준다."""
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
    missing = [h for h in _RULE_COLUMNS if h not in col_of]
    if missing:
        raise ConditionError([f"머리글이 빠져 있습니다: {', '.join(missing)} (양식의 머리글을 바꾸지 마세요)"])
    return header_row, col_of


def _parse_rule_row(ws, r, vals, memo_col, type_map, errors):
    """한 행을 검사해 RuleSpec 을 돌려준다. 건너뛸 행이거나 오류가 있으면 None (오류는 errors 에 추가)."""
    pre = f"기본조건 시트 {r}행: "
    use = norm_text(vals["사용"])
    if use == "":
        errors.append(pre + "'사용' 칸에서 '사용' 또는 '안함'을 선택해 주세요.")
        return None
    if use not in ("사용", "안함"):
        errors.append(pre + f"'사용' 칸에는 '사용' 또는 '안함'만 입력할 수 있습니다. (입력값: {use})")
        return None
    if use == "안함":
        return None

    before = len(errors)
    kind = type_map.get(norm_header(vals["조건유형"]))
    if kind is None:
        errors.append(pre + f"조건 유형이 올바르지 않습니다. (입력값: {norm_text(vals['조건유형']) or '빈 칸'})")
        return None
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

    if len(errors) != before:
        return None
    memo = norm_text(ws.cell(row=r, column=memo_col).value) if memo_col else ""
    return RuleSpec(r, kind, column, op, value, extra, importance, memo)


def read_condition_workbook(path):
    _check_condition_extension(path)

    try:
        wb = load_workbook(path, data_only=True)
    except Exception as e:
        raise ConditionError([f"조건 파일을 열 수 없습니다: {e}"])

    try:
        ws = _get_rule_sheet(wb)
        header_row, col_of = _find_rule_header(ws)
        memo_col = col_of.get("메모")

        type_map = {t.replace(" ", ""): t for t in RULE_TYPES}
        errors = []
        specs = []
        for r in range(header_row + 1, ws.max_row + 1):
            vals = {name: ws.cell(row=r, column=col_of[name]).value for name in _RULE_COLUMNS}
            if all(norm_text(v) == "" for v in vals.values()):
                continue
            spec = _parse_rule_row(ws, r, vals, memo_col, type_map, errors)
            if spec is not None:
                specs.append(spec)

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
        if "학생개인번호1" in [norm_header(c.value) for c in ws[r]]:
            header_row = r
            break
    if header_row is None:
        errors.append(f"'{sheet_name}' 시트에서 머리글(학생개인번호1, 이름1, 학생개인번호2, 이름2)을 찾지 못했습니다.")
        return []
    col_of = {norm_header(c.value): c.column for c in ws[header_row] if norm_header(c.value)}
    names = ["학생개인번호1", "이름1", "학생개인번호2", "이름2"]
    if any(n not in col_of for n in names):
        errors.append(f"'{sheet_name}' 시트의 머리글이 올바르지 않습니다. (학생개인번호1, 이름1, 학생개인번호2, 이름2)")
        return []
    entries = []
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [norm_text(ws.cell(row=r, column=col_of[n]).value) for n in names]
        if not any(vals):
            continue
        if not all(vals):
            errors.append(f"{sheet_name} 시트 {r}행: 학생개인번호1, 이름1, 학생개인번호2, 이름2 네 칸을 모두 입력해 주세요.")
            continue
        entries.append((r, (vals[0], vals[1]), (vals[2], vals[3])))
    return entries
