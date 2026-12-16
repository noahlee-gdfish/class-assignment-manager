"""개별조정 로직 (결과 불러오기, 교체 가능 판단)"""

import os
import random

from openpyxl import load_workbook

from .assignment import AssignmentResult
from .conditions import load_pair_sheets_from_roster, read_condition_workbook
from .errors import ConditionError
from .pairs import build_together_groups, match_avoid_pairs
from .rules import build_matcher, build_rules
from .students import load_student_table
from .utils import class_label, extract_given_name, norm_text, parse_number


def read_result_assignment_map(result_path: str) -> dict[str, str]:
    if not os.path.isfile(result_path):
        raise ConditionError([f"결과 파일을 찾을 수 없습니다: {result_path}"])
    wb = load_workbook(result_path, read_only=True, data_only=True)
    try:
        if "전체편성결과" not in wb.sheetnames:
            raise ConditionError(["결과 엑셀 파일에 '전체편성결과' 시트가 없습니다."])
        ws = wb["전체편성결과"]
        rows = ws.iter_rows(values_only=True)
        header = next(rows, None)
        if not header:
            raise ConditionError(["'전체편성결과' 시트가 비어 있습니다."])

        col_map = {norm_text(h): idx for idx, h in enumerate(header) if norm_text(h)}
        if "학생개인번호" not in col_map or "배정반" not in col_map:
            raise ConditionError(["'전체편성결과' 시트에 '학생개인번호' 또는 '배정반' 열이 없습니다."])

        id_col = col_map["학생개인번호"]
        cls_col = col_map["배정반"]
        assigned_map: dict[str, str] = {}
        for r in rows:
            if not r:
                continue
            sid = norm_text(r[id_col] if id_col < len(r) else "")
            cname = norm_text(r[cls_col] if cls_col < len(r) else "")
            if sid and cname:
                assigned_map[sid] = cname
        return assigned_map
    finally:
        wb.close()


def build_essential_profile(table, specs) -> tuple[list[str], list[tuple], list[str]]:
    """중요도가 '필수'인 조건에 명시된 열 목록과 학생별 동일 속성 시그니처를 만든다."""
    essential_specs = [sp for sp in specs if sp.importance == "필수"]
    hidden_display_cols = {"이름", "반성별", "중점관리"}

    ess_cols: list[str] = []
    for sp in essential_specs:
        col = norm_text(sp.column)
        if col and col not in hidden_display_cols and table.has_col(col) and col not in ess_cols:
            ess_cols.append(col)

    separate_cols = [sp.column for sp in essential_specs if sp.kind == "같은 값 분리"]

    per_rule_values: list[list] = []
    for sp in essential_specs:
        if sp.kind == "같은 값 분리":
            continue
        if sp.kind in ("같은 값 분산", "비율 균형"):
            per_rule_values.append([norm_text(table.value_at(i, sp.column)) for i in range(len(table))])
        elif sp.kind in ("조건학생 분산", "인원 조정"):
            matched = build_matcher(table, sp, []) or [False] * len(table)
            per_rule_values.append([bool(m) for m in matched])
        elif sp.kind in ("평균 균형", "합계 균형"):
            per_rule_values.append([parse_number(table.value_at(i, sp.column)) for i in range(len(table))])

    signatures = [
        tuple(vals[i] for vals in per_rule_values)
        for i in range(len(table))
    ]
    return ess_cols, signatures, separate_cols


class AdjustSession:
    """불러온 반배치 결과와 조건. 교체(swap) 가능 여부를 판단한다."""

    def __init__(self, r_path: str, s_path: str, c_path: str):
        table = load_student_table(s_path)
        for req_col in ("학생개인번호", "이름"):
            if not table.has_col(req_col):
                raise ConditionError([f"학생명단 엑셀에 '{req_col}' 열이 없습니다."])

        assigned_map = read_result_assignment_map(r_path)
        if not assigned_map:
            raise ConditionError(["결과 파일에서 유효한 '학생개인번호 - 배정반' 정보를 읽지 못했습니다."])

        ordered_labels: list[str] = []
        for cname in assigned_map.values():
            if cname not in ordered_labels:
                ordered_labels.append(cname)

        std_order = {class_label(i): i for i in range(max(len(ordered_labels), 30))}
        ordered_labels.sort(
            key=lambda lbl: (0, std_order[lbl], lbl) if lbl in std_order else (1, 0, lbl)
        )

        num_classes = len(ordered_labels)
        label_to_idx = {lbl: idx for idx, lbl in enumerate(ordered_labels)}

        assign = []
        missing_students = []
        for i in range(len(table)):
            sid = norm_text(table.value_at(i, "학생개인번호"))
            cname = assigned_map.get(sid)
            if cname is None or cname not in label_to_idx:
                missing_students.append(f"{sid}({norm_text(table.value_at(i, '이름'))})")
                assign.append(0)
            else:
                assign.append(label_to_idx[cname])

        if missing_students:
            raise ConditionError([
                "결과 파일의 '전체편성결과'에서 반 정보를 찾지 못한 학생이 있습니다: "
                + ", ".join(missing_students[:10])
            ])

        specs = read_condition_workbook(c_path)
        avoid_entries, together_entries = load_pair_sheets_from_roster(s_path)
        avoid_pairs = match_avoid_pairs(table, avoid_entries)
        t_groups, t_pairs, t_warn = build_together_groups(
            table, together_entries, avoid_entries, num_classes
        )

        rng = random.Random(42)
        rules, r_warn = build_rules(table, specs, num_classes, rng)

        self.result_dir = os.path.dirname(os.path.abspath(r_path))
        self.table = table
        self.specs = specs
        self.rules = rules
        self.avoid_pairs = avoid_pairs
        self.together_pairs = t_pairs
        self.together_groups = t_groups
        self.warnings = list(r_warn) + list(t_warn)
        self.num_classes = num_classes
        self.assign = assign
        self.saved_assign = list(assign)  # 마지막으로 불러오거나 저장한 상태
        self.history: list[tuple[int, int, int, int]] = []  # (학생1, 학생2, 원래 반1, 원래 반2)
        self.essential_columns, self.essential_signatures, self.separate_columns = (
            build_essential_profile(table, specs)
        )

    def _sep_value(self, student_idx: int, col: str) -> str:
        raw = self.table.value_at(student_idx, col)
        return extract_given_name(raw) if norm_text(col) == "이름" else norm_text(raw)

    def can_swap(self, i1: int, i2: int) -> bool:
        if i1 == i2:
            return False
        c1, c2 = self.assign[i1], self.assign[i2]
        if c1 == c2:
            return False

        if self.essential_signatures and self.essential_signatures[i1] != self.essential_signatures[i2]:
            return False

        trial = list(self.assign)
        trial[i1], trial[i2] = c2, c1

        for g in self.together_groups:
            if g and len({trial[i] for i in g}) > 1:
                return False
        for a, b in self.together_pairs:
            if trial[a] != trial[b]:
                return False
        for a, b in self.avoid_pairs:
            if trial[a] == trial[b]:
                return False

        for col in self.separate_columns:
            v1 = self._sep_value(i1, col)
            if v1 and any(
                trial[j] == c2 and j != i1 and self._sep_value(j, col) == v1
                for j in range(len(self.table))
            ):
                return False
            v2 = self._sep_value(i2, col)
            if v2 and any(
                trial[j] == c1 and j != i2 and self._sep_value(j, col) == v2
                for j in range(len(self.table))
            ):
                return False

        return True

    def swap(self, i1: int, i2: int):
        self.history.append((i1, i2, self.assign[i1], self.assign[i2]))
        self._exchange(i1, i2)

    def undo_block_reason(self, index: int) -> str | None:
        """해당 내역을 원복할 수 없으면 이유를, 가능하면 None을 돌려준다."""
        i1, i2, c1, c2 = self.history[index]
        if self.assign[i1] != c2 or self.assign[i2] != c1:
            return "이 학생은 이후에 다시 교체되었습니다. 최근 내역부터 원복해 주세요."
        # 마지막 내역은 직전 상태로 돌아가는 것이므로 항상 허용한다.
        if index != len(self.history) - 1 and not self.can_swap(i1, i2):
            return "이후의 교체 때문에 지금 원복하면 조건에 위배됩니다. 최근 내역부터 원복해 주세요."
        return None

    def undo(self, index: int):
        i1, i2, _, _ = self.history.pop(index)
        self._exchange(i1, i2)

    def _exchange(self, i1: int, i2: int):
        trial = list(self.assign)
        trial[i1], trial[i2] = trial[i2], trial[i1]
        self.assign = trial

    def is_changed(self, student_idx: int) -> bool:
        """저장하기 전에 반이 바뀐 학생인지 확인한다."""
        return self.assign[student_idx] != self.saved_assign[student_idx]

    def mark_saved(self):
        self.saved_assign = list(self.assign)

    def swap_candidates(self, base_idx: int) -> list[int]:
        return [i for i in range(len(self.table)) if self.can_swap(base_idx, i)]

    def to_result(self) -> AssignmentResult:
        pen = 0.0
        for i, j in self.avoid_pairs:
            if self.assign[i] == self.assign[j]:
                pen += 1000.0
        for i, j in self.together_pairs:
            if self.assign[i] != self.assign[j]:
                pen += 1000.0
        return AssignmentResult(
            assign=list(self.assign),
            rules=self.rules,
            avoid_pairs=self.avoid_pairs,
            warnings=self.warnings,
            penalty=pen,
            together_pairs=self.together_pairs,
            together_groups=self.together_groups,
        )
