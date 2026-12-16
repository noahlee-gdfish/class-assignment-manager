"""화면 (tkinter GUI)"""

from datetime import datetime
import os
import queue
import random
import sys
import threading

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
except ImportError:  # 화면이 없는 환경(테스트 등)
    tk = filedialog = messagebox = ttk = None

try:
    import winreg
except ImportError:
    winreg = None

from openpyxl import load_workbook

from .assignment import AssignmentResult, assign_classes
from .conditions import load_pair_sheets_from_roster, read_condition_workbook
from .constants import REG_PATH
from .errors import ConditionError
from .excel_writer import write_result_excel
from .file_utils import LOCKED_MSG, is_file_locked
from .hwpx_writer import write_result_hwpx
from .pairs import build_together_groups, match_avoid_pairs
from .rules import build_matcher, build_rules
from .students import load_student_table
from .utils import class_label, extract_given_name, norm_text, parse_number


class IndividualAdjustTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, style="App.TFrame")
        self.app = app

        self.result_file_path = tk.StringVar()
        self.roster_file_path = tk.StringVar()
        self.cond_file_path = tk.StringVar()
        self.make_hwpx_var = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(
            value="반배치 결과, 학생명단, 조건파일을 확인한 뒤 [불러오기 및 조건 적용]을 눌러 주세요."
        )

        self.table = None
        self.specs = []
        self.rules = []
        self.avoid_pairs = []
        self.together_pairs = []
        self.together_groups = []
        self.warnings = []
        self.num_classes = 0
        self.label_to_class_idx: dict[str, int] = {}
        self.assign: list[int] = []

        self.essential_columns: list[str] = []
        self.essential_signatures: list[tuple] = []
        self.separate_columns: list[str] = []

        self.class_trees: dict[str, ttk.Treeview] = {}
        self.selected_student_idx: int | None = None
        self.candidate_indices: list[int] = []

        self._build_ui()
        self.sync_paths_from_app()

    def sync_paths_from_app(self):
        """반편성 탭(레지스트리)에 불러온 학생명단/조건파일 경로를 동기화한다."""
        r_cur = self.app.student_file_path.get().strip()
        c_cur = self.app.basic_cond_path.get().strip()
        if r_cur and not self.roster_file_path.get().strip():
            self.roster_file_path.set(r_cur)
        if c_cur and not self.cond_file_path.get().strip():
            self.cond_file_path.set(c_cur)

    def _create_scrollable_treeview(self, parent, columns: list[tuple[str, str, int]], height: int = 16):
        """가로·세로 스크롤바가 연결된 Treeview를 생성하고 (tree, container)를 돌려준다."""
        container = ttk.Frame(parent, style="Card.TFrame")
        container.pack(fill="both", expand=True)
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)

        col_ids = [c_id for c_id, _, _ in columns]
        tree = ttk.Treeview(container, columns=col_ids, show="headings", height=height)
        vsb = ttk.Scrollbar(container, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(container, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        for c_id, title, width in columns:
            tree.heading(c_id, text=title)
            tree.column(c_id, width=width, minwidth=34, anchor="center", stretch=False)

        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        return tree

    def _build_ui(self):
        outer = ttk.Frame(self, style="App.TFrame", padding=(14, 10))
        outer.pack(fill="both", expand=True)

        top_card = ttk.Frame(outer, style="Card.TFrame", padding=(14, 10))
        top_card.pack(fill="x")
        top_card.columnconfigure(1, weight=1)

        # 입력 순서: 반배치 결과 -> 학생명단 -> 조건파일
        self._create_file_row(top_card, "반배치 결과 (엑셀)", self.result_file_path, 0, sync_target=None)
        self._create_file_row(
            top_card,
            "학생명단 (엑셀)",
            self.roster_file_path,
            1,
            sync_target=self.app.student_file_path,
        )
        self._create_file_row(
            top_card,
            "조건파일 (엑셀)",
            self.cond_file_path,
            2,
            sync_target=self.app.basic_cond_path,
        )

        action_row = tk.Frame(top_card, bg="#1A1D24")
        action_row.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(8, 2))

        tk.Button(
            action_row,
            text="불러오기 및 조건 적용",
            command=self.load_and_prepare,
            bg="#2B4C7E",
            activebackground="#355C96",
            fg="#F3F4F6",
            activeforeground="#FFFFFF",
            font=("맑은 고딕", 9, "bold"),
            relief="flat",
            padx=12,
            pady=5,
            cursor="hand2",
        ).pack(side="left")

        tk.Checkbutton(
            action_row,
            text="HWPX 함께 생성 (현재반/진급반)",
            variable=self.make_hwpx_var,
            bg="#1A1D24",
            fg="#F3F4F6",
            activebackground="#1A1D24",
            activeforeground="#FFFFFF",
            selectcolor="#121418",
            highlightthickness=0,
            bd=0,
            font=("맑은 고딕", 9, "bold"),
        ).pack(side="left", padx=(14, 0))

        tk.Button(
            action_row,
            text="조정 결과 저장 (xlsx/hwpx)",
            command=self.save_adjusted_outputs,
            bg="#2B4C7E",
            activebackground="#355C96",
            fg="#F3F4F6",
            activeforeground="#FFFFFF",
            font=("맑은 고딕", 9, "bold"),
            relief="flat",
            padx=12,
            pady=5,
            cursor="hand2",
        ).pack(side="right")

        split = ttk.PanedWindow(outer, orient="horizontal")
        split.pack(fill="both", expand=True, pady=(10, 6))

        left_card = ttk.Frame(split, style="Card.TFrame", padding=8)
        ttk.Label(left_card, text="배정반별 학생목록", style="Section.TLabel").pack(anchor="w", pady=(0, 6))
        self.class_notebook = ttk.Notebook(left_card)
        self.class_notebook.pack(fill="both", expand=True)
        split.add(left_card, weight=3)

        right_card = ttk.Frame(split, style="Card.TFrame", padding=8)
        ttk.Label(right_card, text="Swap 가능 후보목록", style="Section.TLabel").pack(anchor="w")
        self.selected_info_label = ttk.Label(
            right_card,
            text="기준 학생을 클릭해 주세요.",
            style="Field.TLabel",
            wraplength=420,
        )
        self.selected_info_label.pack(anchor="w", pady=(4, 6))

        self.cand_tree = self._create_scrollable_treeview(
            right_card,
            [
                ("class", "반", 55),
                ("id", "학생개인번호", 95),
                ("name", "이름", 85),
                ("gender", "성별", 60),
            ],
            height=15,
        )
        self.cand_tree.bind("<Double-1>", lambda _e: self.swap_selected_student())

        tk.Button(
            right_card,
            text="선택 학생과 Swap 실행",
            command=self.swap_selected_student,
            bg="#2B4C7E",
            activebackground="#355C96",
            fg="#F3F4F6",
            activeforeground="#FFFFFF",
            font=("맑은 고딕", 9, "bold"),
            relief="flat",
            pady=6,
            cursor="hand2",
        ).pack(fill="x", pady=(8, 0))
        split.add(right_card, weight=2)

        ttk.Label(outer, textvariable=self.status_var, style="Status.TLabel", wraplength=1120).pack(anchor="w")

    def _create_file_row(self, parent, label_text, path_var, row_idx, sync_target=None):
        ttk.Label(parent, text=label_text, style="Field.TLabel").grid(
            row=row_idx, column=0, sticky="w", pady=3, padx=(0, 10)
        )
        entry = tk.Entry(
            parent,
            textvariable=path_var,
            relief="solid",
            bd=1,
            bg="#121418",
            fg="#F9FAFB",
            insertbackground="#6894C9",
            highlightthickness=1,
            highlightbackground="#4B5563",
            highlightcolor="#6894C9",
            font=("맑은 고딕", 9),
        )
        entry.bind("<Key>", lambda _e: "break")
        entry.grid(row=row_idx, column=1, sticky="ew", pady=3, padx=(0, 8), ipady=3)
        ttk.Button(
            parent,
            text="파일 찾기",
            style="Browse.TButton",
            command=lambda: self._browse_xlsx(path_var, sync_target),
            width=12,
        ).grid(row=row_idx, column=2, pady=3)

    def _browse_xlsx(self, path_var, sync_target=None):
        init_dir = (
            os.path.dirname(path_var.get())
            if path_var.get()
            else self.app._get_app_base_dir()
        )
        picked = filedialog.askopenfilename(
            title="엑셀 파일 선택",
            initialdir=init_dir,
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if picked:
            norm_p = os.path.normpath(picked)
            path_var.set(norm_p)
            if sync_target is not None:
                sync_target.set(norm_p)
                self.app.save_config()

    def _read_result_assignment_map(self, result_path: str) -> dict[str, str]:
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

    def _build_essential_profile(self, table, specs) -> tuple[list[str], list[tuple], list[str]]:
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

    def _sep_value(self, student_idx: int, col: str) -> str:
        raw = self.table.value_at(student_idx, col)
        return extract_given_name(raw) if norm_text(col) == "이름" else norm_text(raw)

    def _can_swap_students(self, i1: int, i2: int) -> bool:
        if self.table is None or i1 == i2:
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

    def _compact_col_width(self, col_name: str) -> int:
        """열 헤더와 실제 데이터 길이에 맞춰 타이트한 픽셀 폭을 계산한다."""
        if self.table is None or not self.table.has_col(col_name):
            return max(44, len(col_name) * 13 + 12)
        sample_vals = [norm_text(self.table.value_at(i, col_name)) for i in range(len(self.table))]
        max_chars = max([len(col_name)] + [len(v) for v in sample_vals])
        return max(42, min(110, max_chars * 13 + 14))

    def _student_columns_spec(self) -> list[tuple[str, str, int]]:
        base_cols = [
            ("id", "학생개인번호", 84),
            ("name", "이름", 68),
            ("gender", "성별", 42),
        ]
        extra_cols = [
            (f"ess_{idx}", col, self._compact_col_width(col))
            for idx, col in enumerate(self.essential_columns)
        ]
        return base_cols + extra_cols

    def _reconfigure_candidate_tree(self):
        cols = [("class", "반", 36)] + self._student_columns_spec()
        col_ids = [c_id for c_id, _, _ in cols]
        self.cand_tree.configure(columns=col_ids)
        for c_id, title, width in cols:
            self.cand_tree.heading(c_id, text=title)
            self.cand_tree.column(c_id, width=width, minwidth=34, anchor="center", stretch=False)

    def _student_row_values(self, student_idx: int) -> tuple:
        base_vals = [
            norm_text(self.table.value_at(student_idx, "학생개인번호")),
            norm_text(self.table.value_at(student_idx, "이름")),
            norm_text(self.table.value_at(student_idx, "성별")),
        ]
        ess_vals = [
            norm_text(self.table.value_at(student_idx, col))
            for col in self.essential_columns
        ]
        return tuple(base_vals + ess_vals)

    def load_and_prepare(self):
        r_path = self.result_file_path.get().strip()
        s_path = self.roster_file_path.get().strip()
        c_path = self.cond_file_path.get().strip()

        if not r_path or not s_path or not c_path:
            messagebox.showwarning(
                "입력 확인",
                "반배치 결과 파일, 학생명단 파일, 조건파일을 모두 선택해 주세요.",
            )
            return

        try:
            table = load_student_table(s_path)
            for req_col in ("학생개인번호", "이름"):
                if not table.has_col(req_col):
                    raise ConditionError([f"학생명단 엑셀에 '{req_col}' 열이 없습니다."])

            assigned_map = self._read_result_assignment_map(r_path)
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

            self.table = table
            self.specs = specs
            self.rules = rules
            self.avoid_pairs = avoid_pairs
            self.together_pairs = t_pairs
            self.together_groups = t_groups
            self.warnings = list(r_warn) + list(t_warn)
            self.num_classes = num_classes
            self.label_to_class_idx = label_to_idx
            self.assign = assign

            self.essential_columns, self.essential_signatures, self.separate_columns = (
                self._build_essential_profile(table, specs)
            )

            self.selected_student_idx = None
            self.candidate_indices = []
            self.selected_info_label.config(text="기준 학생을 클릭해 주세요.")
            self._reconfigure_candidate_tree()
            self.cand_tree.delete(*self.cand_tree.get_children())

            self._rebuild_class_tabs()
            self.status_var.set(
                f"불러오기 완료: 총 {len(table)}명 / {num_classes}개 반 "
                f"(필수조건 열: {', '.join(self.essential_columns) or '없음'})"
            )
        except ConditionError as e:
            messagebox.showerror("입력/조건 확인", "\n".join(e.messages[:15]))
        except Exception as e:
            messagebox.showerror("오류", f"데이터를 불러오는 중 오류가 발생했습니다:\n{e}")

    def _rebuild_class_tabs(self):
        for tab_id in self.class_notebook.tabs():
            self.class_notebook.forget(tab_id)
        self.class_trees.clear()

        if self.table is None:
            return

        cols = self._student_columns_spec()

        for c_idx in range(self.num_classes):
            c_label = class_label(c_idx)
            members = [i for i, c in enumerate(self.assign) if c == c_idx]
            members.sort(
                key=lambda i: (
                    norm_text(self.table.value_at(i, "이름")),
                    norm_text(self.table.value_at(i, "학생개인번호")),
                )
            )

            tab = ttk.Frame(self.class_notebook, style="Card.TFrame", padding=4)
            self.class_notebook.add(tab, text=c_label)

            tree = self._create_scrollable_treeview(tab, cols, height=16)

            for s_idx in members:
                tree.insert("", "end", iid=str(s_idx), values=self._student_row_values(s_idx))

            tree.bind("<<TreeviewSelect>>", lambda _e, t=tree: self._on_select_student(t))
            self.class_trees[c_label] = tree

    def _on_select_student(self, tree: ttk.Treeview):
        sel = tree.selection()
        if not sel or self.table is None:
            return
        s_idx = int(sel[0])
        self.selected_student_idx = s_idx

        sid = norm_text(self.table.value_at(s_idx, "학생개인번호"))
        name = norm_text(self.table.value_at(s_idx, "이름"))
        gender = norm_text(self.table.value_at(s_idx, "성별"))
        cur_class = class_label(self.assign[s_idx])
        self.selected_info_label.config(text=f"선택: [{cur_class}] {name} ({sid}, {gender})")
        self._refresh_swap_candidates(s_idx)

    def _refresh_swap_candidates(self, base_idx: int):
        self.cand_tree.delete(*self.cand_tree.get_children())
        self.candidate_indices = []
        if self.table is None:
            return

        for other_idx in range(len(self.table)):
            if self._can_swap_students(base_idx, other_idx):
                self.candidate_indices.append(other_idx)
                row_vals = (class_label(self.assign[other_idx]),) + self._student_row_values(other_idx)
                self.cand_tree.insert("", "end", iid=str(other_idx), values=row_vals)

    def swap_selected_student(self):
        if self.table is None or self.selected_student_idx is None:
            messagebox.showinfo("안내", "먼저 반별 목록에서 기준 학생을 선택해 주세요.")
            return
        cand_sel = self.cand_tree.selection()
        if not cand_sel:
            messagebox.showinfo("안내", "Swap할 대상 학생을 목록에서 선택해 주세요.")
            return

        i1 = self.selected_student_idx
        i2 = int(cand_sel[0])

        if not self._can_swap_students(i1, i2):
            messagebox.showwarning("조건 위배", "선택한 학생과 교체하면 필수조건 또는 관계 조건에 위배됩니다.")
            return

        trial = list(self.assign)
        trial[i1], trial[i2] = trial[i2], trial[i1]
        self.assign = trial

        n1 = norm_text(self.table.value_at(i1, "이름"))
        n2 = norm_text(self.table.value_at(i2, "이름"))
        c1 = class_label(self.assign[i1])
        c2 = class_label(self.assign[i2])

        self._rebuild_class_tabs()
        self.selected_student_idx = None
        self.candidate_indices = []
        self.cand_tree.delete(*self.cand_tree.get_children())
        self.selected_info_label.config(text=f"교체 완료: {n1}({c1}) ↔ {n2}({c2})")
        self.status_var.set(f"Swap 완료({n1} ↔ {n2}): 저장 시 변경된 반과 반 번호가 다시 할당됩니다.")

    def _build_assignment_result(self) -> AssignmentResult:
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

    def save_adjusted_outputs(self):
        if self.table is None or not self.assign:
            messagebox.showinfo("안내", "먼저 데이터를 불러오고 반을 조정해 주세요.")
            return

        make_hwpx = self.make_hwpx_var.get()
        out_dir, _, hwpx_paths = self.app._build_output_paths(
            self.roster_file_path.get().strip(), make_hwpx=make_hwpx
        )
        excel_path = os.path.join(out_dir, "반배치_결과_개별조정.xlsx")
        if hwpx_paths:
            hwpx_paths = {
                "current": os.path.join(out_dir, "반배치_결과_개별조정_현재반_기준.hwpx"),
                "assigned": os.path.join(out_dir, "반배치_결과_개별조정_진급반_기준.hwpx"),
            }

        try:
            os.makedirs(out_dir, exist_ok=True)
            result_obj = self._build_assignment_result()
            s_name = os.path.basename(self.roster_file_path.get().strip())
            c_name = os.path.basename(self.cond_file_path.get().strip())

            unresolved = write_result_excel(
                excel_path, self.table, result_obj, self.num_classes, s_name, c_name
            )
            saved_names = [os.path.basename(excel_path)]

            if hwpx_paths:
                for mode in ("current", "assigned"):
                    write_result_hwpx(
                        hwpx_paths[mode], self.table, result_obj, self.num_classes, group_by=mode
                    )
                    saved_names.append(os.path.basename(hwpx_paths[mode]))

            msg = f"저장 완료 : {out_dir}\n" + "\n".join(f"  - {n}" for n in saved_names)
            if unresolved:
                msg += f"\n  (기피 충돌 {len(unresolved)}건 → '조건검증' 시트 확인)"
            self.status_var.set(msg)
            messagebox.showinfo("저장 완료", msg)
        except Exception as e:
            messagebox.showerror("저장 오류", f"결과 파일 생성 중 오류가 발생했습니다:\n{e}")


class ClassAssignmentApp:

    def __init__(self, root, version="", developer=""):
        self.root = root
        self.version = version
        self.developer = developer
        self.root.title("학급 반 편성 매니저")
        self.root.geometry("1180x680")
        self.root.minsize(1080, 580)
        self.root.configure(bg="#0D0F12")

        self.student_file_path = tk.StringVar()
        self.basic_cond_path = tk.StringVar()
        self.class_count_var = tk.StringVar(value="6")
        self.neis_easyedu_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="파일과 편성 반 개수를 확인한 뒤 실행해 주세요.")
        self.msg_queue = queue.Queue()
        self.retry_event = threading.Event()
        self.retry_answer = False

        self.adjust_tab: IndividualAdjustTab | None = None

        self.setup_styles()
        self.load_saved_config()
        self.create_widgets()

    def setup_styles(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        bg_app = "#0D0F12"
        bg_card = "#1A1D24"
        border_card = "#2E3440"
        fg_primary = "#F3F4F6"
        fg_secondary = "#E5E7EB"
        fg_muted = "#9CA3AF"
        progress_fill = "#3B6EA5"

        style.configure("App.TFrame", background=bg_app)
        style.configure(
            "Card.TFrame",
            background=bg_card,
            relief="solid",
            borderwidth=1,
            bordercolor=border_card,
        )
        style.configure("Title.TLabel", background=bg_app, foreground=fg_primary, font=("맑은 고딕", 16, "bold"))
        style.configure("Section.TLabel", background=bg_card, foreground=fg_primary, font=("맑은 고딕", 10, "bold"))
        style.configure("Field.TLabel", background=bg_card, foreground=fg_secondary, font=("맑은 고딕", 10))
        style.configure("Status.TLabel", background=bg_app, foreground=fg_muted, font=("맑은 고딕", 9))
        style.configure("TSeparator", background=border_card)

        style.configure(
            "Browse.TButton",
            background="#22262E",
            foreground=fg_primary,
            bordercolor="#3B4252",
            lightcolor="#22262E",
            darkcolor="#22262E",
            font=("맑은 고딕", 9, "bold"),
            padding=(8, 4),
        )
        style.map(
            "Browse.TButton",
            background=[("active", "#2C323D"), ("pressed", "#1B1E25")],
            foreground=[("active", "#FFFFFF"), ("disabled", "#6B7280")],
            bordercolor=[("active", "#5879A6")],
        )

        style.configure(
            "Dark.Horizontal.TProgressbar",
            troughcolor="#15181E",
            background=progress_fill,
            bordercolor="#2B303B",
            lightcolor=progress_fill,
            darkcolor=progress_fill,
        )

        style.configure("TNotebook", background=bg_app, borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            background="#1A1D24",
            foreground=fg_secondary,
            padding=(12, 5),
            font=("맑은 고딕", 9, "bold"),
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", "#2B4C7E")],
            foreground=[("selected", "#FFFFFF")],
        )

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
        outer = ttk.Frame(self.root, style="App.TFrame", padding=(18, 14))
        outer.pack(fill="both", expand=True)

        ttk.Label(outer, text="학급 반 편성 매니저", style="Title.TLabel").pack(anchor="w")

        notebook = ttk.Notebook(outer)
        notebook.pack(fill="both", expand=True, pady=(8, 0))

        assign_tab = ttk.Frame(notebook, style="App.TFrame", padding=(4, 8))
        self.adjust_tab = IndividualAdjustTab(notebook, self)

        notebook.add(assign_tab, text="반편성")
        notebook.add(self.adjust_tab, text="개별조정")
        notebook.bind("<<NotebookTabChanged>>", lambda _e: self.adjust_tab.sync_paths_from_app())

        card = ttk.Frame(assign_tab, style="Card.TFrame", padding=(18, 14))
        card.pack(fill="x")
        card.columnconfigure(1, weight=1)

        ttk.Label(card, text="입력 파일 설정", style="Section.TLabel").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 8)
        )
        self.create_file_row(
            card,
            "학생명단 (엑셀)",
            self.student_file_path,
            1,
            [("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        self.create_file_row(
            card,
            "조건파일 (엑셀)",
            self.basic_cond_path,
            2,
            [("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )

        ttk.Separator(card, orient="horizontal").grid(row=3, column=0, columnspan=3, sticky="ew", pady=(8, 10))

        ttk.Label(card, text="편성 반 개수", style="Field.TLabel").grid(row=4, column=0, sticky="w", pady=4)
        count_box = tk.Frame(card, bg="#1A1D24")
        count_box.grid(row=4, column=1, columnspan=2, sticky="w", pady=4)
        tk.Entry(
            count_box,
            textvariable=self.class_count_var,
            width=8,
            font=("맑은 고딕", 10, "bold"),
            justify="center",
            relief="solid",
            bd=1,
            bg="#121418",
            fg="#F9FAFB",
            insertbackground="#6894C9",
            highlightthickness=1,
            highlightbackground="#4B5563",
            highlightcolor="#6894C9",
        ).pack(side="left", ipady=2)
        tk.Label(count_box, text="개 반", bg="#1A1D24", fg="#E5E7EB", font=("맑은 고딕", 9)).pack(
            side="left", padx=(6, 0)
        )

        easyedu_chk = tk.Checkbutton(
            card,
            text="이지에듀형식 출력 (hwpx 파일 추가 생성)",
            variable=self.neis_easyedu_var,
            bg="#1A1D24",
            fg="#F3F4F6",
            activebackground="#1A1D24",
            activeforeground="#FFFFFF",
            selectcolor="#121418",
            highlightthickness=0,
            bd=0,
            font=("맑은 고딕", 10, "bold"),
        )
        easyedu_chk.grid(row=5, column=0, columnspan=3, sticky="w", pady=(8, 2))

        self.run_btn = tk.Button(
            assign_tab,
            text="반 편성 실행 및 저장",
            command=self.run_assignment,
            bg="#2B4C7E",
            activebackground="#355C96",
            fg="#F3F4F6",
            activeforeground="#FFFFFF",
            disabledforeground="#6B7280",
            font=("맑은 고딕", 11, "bold"),
            relief="flat",
            bd=0,
            pady=11,
            cursor="hand2",
        )
        self.run_btn.bind(
            "<Enter>",
            lambda _e: self.run_btn.config(bg="#355C96") if self.run_btn["state"] == "normal" else None,
        )
        self.run_btn.bind(
            "<Leave>",
            lambda _e: self.run_btn.config(bg="#2B4C7E") if self.run_btn["state"] == "normal" else None,
        )
        self.run_btn.pack(fill="x", pady=(14, 10))

        self.progress = ttk.Progressbar(
            assign_tab, style="Dark.Horizontal.TProgressbar", mode="determinate", maximum=100
        )
        self.progress.pack(fill="x", pady=(0, 6))
        ttk.Label(assign_tab, textvariable=self.status_var, style="Status.TLabel", wraplength=1120).pack(
            anchor="w"
        )

        footer_box = tk.Frame(outer, bg="#0D0F12")
        footer_box.pack(side="bottom", fill="x", pady=(6, 0))

        tk.Label(
            footer_box,
            text=f"개발자 : {self.developer} | 버전 : v{self.version}",
            bg="#0D0F12",
            fg="#9CA3AF",
            font=("맑은 고딕", 9),
        ).pack(anchor="e", pady=0)

    def create_file_row(self, parent, label_text, path_var, row_idx, filetypes):
        ttk.Label(parent, text=label_text, style="Field.TLabel").grid(
            row=row_idx, column=0, sticky="w", pady=5, padx=(0, 12)
        )
        entry = tk.Entry(
            parent,
            textvariable=path_var,
            relief="solid",
            bd=1,
            bg="#121418",
            fg="#F9FAFB",
            insertbackground="#6894C9",
            highlightthickness=1,
            highlightbackground="#4B5563",
            highlightcolor="#6894C9",
            font=("맑은 고딕", 9),
        )
        entry.bind("<Key>", lambda _e: "break")
        entry.grid(row=row_idx, column=1, sticky="ew", pady=5, padx=(0, 8), ipady=4)
        ttk.Button(
            parent,
            text="파일 찾기",
            style="Browse.TButton",
            command=lambda: self.browse_file(path_var, filetypes),
            width=16,
        ).grid(row=row_idx, column=2, pady=5)

    def browse_file(self, path_var, filetypes):
        initial_dir = os.path.dirname(path_var.get()) if path_var.get() else os.getcwd()
        file_path = filedialog.askopenfilename(title="파일 선택", initialdir=initial_dir, filetypes=filetypes)
        if file_path:
            norm_p = os.path.normpath(file_path)
            path_var.set(norm_p)
            self.save_config()
            if self.adjust_tab is not None:
                if path_var is self.student_file_path:
                    self.adjust_tab.roster_file_path.set(norm_p)
                elif path_var is self.basic_cond_path:
                    self.adjust_tab.cond_file_path.set(norm_p)

    def _get_app_base_dir(self) -> str:
        if getattr(sys, "frozen", False) and getattr(sys, "executable", None):
            return os.path.dirname(os.path.abspath(sys.executable))
        if sys.argv and sys.argv[0]:
            return os.path.dirname(os.path.abspath(sys.argv[0]))
        return os.getcwd()

    def _build_output_paths(self, student_file_path: str, make_hwpx: bool):
        base_dir = self._get_app_base_dir()
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_dir = os.path.join(base_dir, f"결과_{timestamp}")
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
        self.run_btn.config(state="disabled", bg="#22262F")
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
            for col in ("학생개인번호", "이름"):
                if col not in table.columns:
                    raise ConditionError([f"학생명단 엑셀에 '{col}' 열이 없습니다."])

            specs = read_condition_workbook(b_path)
            avoid_entries, together_entries = load_pair_sheets_from_roster(s_path)

            result = assign_classes(
                table,
                specs,
                avoid_entries,
                num_classes,
                progress=lambda f: q.put(("progress", f)),
                together_entries=together_entries,
            )
            q.put(("status", "결과 엑셀 파일을 만드는 중입니다..."))
            while True:
                try:
                    unresolved = write_result_excel(
                        save_path,
                        table,
                        result,
                        num_classes,
                        os.path.basename(s_path),
                        os.path.basename(b_path),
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
                            write_result_hwpx(h_path, table, result, num_classes, group_by=mode)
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
            self.run_btn.config(state="normal", bg="#2B4C7E")
        else:
            self.root.after(100, self._poll)