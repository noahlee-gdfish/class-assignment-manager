"""학생명단 테이블 및 엑셀 로딩"""

import itertools
import os
from openpyxl import load_workbook

from .errors import ConditionError
from .utils import norm_header, norm_text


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
            if "학생개인번호" in normed and "이름" in normed:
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
        name_col_pos = None
        for idx, h in enumerate(header_row):
            name = norm_text(h)
            if name:
                if name == "이름" and name_col_pos is None:
                    name_col_pos = len(columns)
                columns.append(name)
                valid_indices.append(idx)

        rows = []
        for raw_row in itertools.chain(remaining, row_iter):
            picked = [raw_row[idx] if idx < len(raw_row) else None for idx in valid_indices]
            if not any(norm_text(v) != "" for v in picked):
                continue
            if name_col_pos is not None and norm_text(picked[name_col_pos]) == "":
                continue
            rows.append(picked)

        return StudentTable(columns, rows)
    finally:
        if wb is not None:
            wb.close()
