"""개별조정 탭 화면"""

from datetime import datetime
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from .adjust import AdjustSession
from .errors import ConditionError
from .excel_writer import write_result_excel
from .history_panel import HistoryPanel
from .hwpx_writer import write_result_hwpx
from .settings import get_app_base_dir
from .theme import action_button, create_scrollable_treeview
from .utils import class_label, norm_text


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

        self.session: AdjustSession | None = None

        self.class_trees: dict[str, ttk.Treeview] = {}
        self.selected_student_idx: int | None = None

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

        action_button(action_row, "불러오기 및 조건 적용", self.load_and_prepare, padx=12).pack(side="left")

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

        action_button(action_row, "조정 결과 저장 (xlsx/hwpx)", self.save_adjusted_outputs, padx=12).pack(side="right")

        body = ttk.Frame(outer, style="App.TFrame")
        body.pack(fill="both", expand=True, pady=(10, 6))

        # 내역 패널을 먼저 배치해야 창이 좁아져도 오른쪽에서 잘리지 않는다.
        self.history_panel = HistoryPanel(body, on_undo=self.undo_swap)
        self.history_panel.pack(side="right", fill="y", padx=(6, 0))

        # 학생목록과 후보목록은 항상 같은 폭을 갖는다.
        split = ttk.Frame(body, style="App.TFrame")
        split.pack(side="left", fill="both", expand=True)
        split.columnconfigure((0, 1), weight=1, uniform="list")
        split.rowconfigure(0, weight=1)

        left_card = ttk.Frame(split, style="Card.TFrame", padding=8)
        ttk.Label(left_card, text="배정반별 학생목록", style="Section.TLabel").pack(anchor="w", pady=(0, 6))
        self.class_notebook = ttk.Notebook(left_card, style="Class.TNotebook")
        self.class_notebook.pack(fill="both", expand=True)
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 3))

        right_card = ttk.Frame(split, style="Card.TFrame", padding=8)
        ttk.Label(right_card, text="Swap 가능 후보목록", style="Section.TLabel").pack(anchor="w")
        self.selected_info_label = ttk.Label(
            right_card,
            text="기준 학생을 클릭해 주세요.",
            style="Field.TLabel",
            wraplength=420,
        )
        self.selected_info_label.pack(anchor="w", pady=(4, 6))

        cand_area = ttk.Frame(right_card, style="Card.TFrame")
        cand_area.pack(fill="both", expand=True)
        self.cand_tree = create_scrollable_treeview(
            cand_area,
            [
                ("class", "반", 55),
                ("id", "학생개인번호", 95),
                ("name", "이름", 85),
                ("gender", "성별", 60),
            ],
            height=5,
        )
        self.cand_tree.master.pack_forget()  # 불러오기 전에는 표를 숨겨 둔다.
        self.cand_tree.bind("<Double-1>", lambda _e: self.swap_selected_student())

        action_button(right_card, "선택 학생과 Swap 실행", self.swap_selected_student, pady=6).pack(
            fill="x", pady=(8, 0)
        )
        right_card.grid(row=0, column=1, sticky="nsew", padx=(3, 0))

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
            else get_app_base_dir()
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

    def _compact_col_width(self, col_name: str) -> int:
        """열 헤더와 실제 데이터 길이에 맞춰 타이트한 픽셀 폭을 계산한다."""
        if self.session is None or not self.session.table.has_col(col_name):
            return max(44, len(col_name) * 13 + 12)
        sample_vals = [norm_text(self.session.table.value_at(i, col_name)) for i in range(len(self.session.table))]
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
            for idx, col in enumerate(self.session.essential_columns)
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
            norm_text(self.session.table.value_at(student_idx, "학생개인번호")),
            norm_text(self.session.table.value_at(student_idx, "이름")),
            norm_text(self.session.table.value_at(student_idx, "성별")),
        ]
        ess_vals = [
            norm_text(self.session.table.value_at(student_idx, col))
            for col in self.session.essential_columns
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
            session = AdjustSession(r_path, s_path, c_path)
            self.session = session

            self.selected_student_idx = None
            self.selected_info_label.config(text="기준 학생을 클릭해 주세요.")
            self._reconfigure_candidate_tree()
            self.cand_tree.master.pack(fill="both", expand=True)
            self.cand_tree.delete(*self.cand_tree.get_children())

            self._rebuild_class_tabs()
            self._refresh_history()
            self.status_var.set(
                f"불러오기 완료: 총 {len(session.table)}명 / {session.num_classes}개 반 "
                f"(필수조건 열: {', '.join(session.essential_columns) or '없음'})"
            )
        except ConditionError as e:
            messagebox.showerror("입력/조건 확인", "\n".join(e.messages[:15]))
        except Exception as e:
            messagebox.showerror("오류", f"데이터를 불러오는 중 오류가 발생했습니다:\n{e}")

    def _rebuild_class_tabs(self):
        for tab_id in self.class_notebook.tabs():
            self.class_notebook.forget(tab_id)
        self.class_trees.clear()

        if self.session is None:
            return

        cols = self._student_columns_spec()

        for c_idx in range(self.session.num_classes):
            c_label = class_label(c_idx)
            tab = ttk.Frame(self.class_notebook, style="Card.TFrame", padding=4)
            self.class_notebook.add(tab, text=c_label)

            tree = create_scrollable_treeview(tab, cols, height=5)
            tree.tag_configure("changed", background="#FFD966", foreground="#000000")
            tree.bind("<<TreeviewSelect>>", lambda _e, t=tree: self._on_select_student(t))
            self.class_trees[c_label] = tree
            self._fill_class_tree(c_idx)

    def _fill_class_tree(self, c_idx: int):
        """해당 반의 학생 목록만 다시 채운다. 보고 있던 탭과 스크롤 위치는 유지된다."""
        tree = self.class_trees[class_label(c_idx)]
        x_pos, y_pos = tree.xview()[0], tree.yview()[0]
        tree.delete(*tree.get_children())

        members = [i for i, c in enumerate(self.session.assign) if c == c_idx]
        members.sort(
            key=lambda i: (
                norm_text(self.session.table.value_at(i, "이름")),
                norm_text(self.session.table.value_at(i, "학생개인번호")),
            )
        )
        for s_idx in members:
            tags = ("changed",) if self.session.is_changed(s_idx) else ()
            tree.insert("", "end", iid=str(s_idx), values=self._student_row_values(s_idx), tags=tags)

        tree.update_idletasks()
        tree.xview_moveto(x_pos)
        tree.yview_moveto(y_pos)

    def _on_select_student(self, tree: ttk.Treeview):
        sel = tree.selection()
        if not sel or self.session is None:
            return
        s_idx = int(sel[0])
        self.selected_student_idx = s_idx

        sid = norm_text(self.session.table.value_at(s_idx, "학생개인번호"))
        name = norm_text(self.session.table.value_at(s_idx, "이름"))
        gender = norm_text(self.session.table.value_at(s_idx, "성별"))
        cur_class = class_label(self.session.assign[s_idx])
        self.selected_info_label.config(text=f"선택: [{cur_class}] {name} ({sid}, {gender})")
        self._refresh_swap_candidates(s_idx)

    def _refresh_swap_candidates(self, base_idx: int):
        self.cand_tree.delete(*self.cand_tree.get_children())
        if self.session is None:
            return

        for other_idx in self.session.swap_candidates(base_idx):
            row_vals = (class_label(self.session.assign[other_idx]),) + self._student_row_values(other_idx)
            self.cand_tree.insert("", "end", iid=str(other_idx), values=row_vals)

    def swap_selected_student(self):
        if self.session is None or self.selected_student_idx is None:
            messagebox.showinfo("안내", "먼저 반별 목록에서 기준 학생을 선택해 주세요.")
            return
        cand_sel = self.cand_tree.selection()
        if not cand_sel:
            messagebox.showinfo("안내", "Swap할 대상 학생을 목록에서 선택해 주세요.")
            return

        i1 = self.selected_student_idx
        i2 = int(cand_sel[0])

        if not self.session.can_swap(i1, i2):
            messagebox.showwarning("조건 위배", "선택한 학생과 교체하면 필수조건 또는 관계 조건에 위배됩니다.")
            return

        self.session.swap(i1, i2)
        n1, n2 = self._student_name(i1), self._student_name(i2)
        c1 = class_label(self.session.assign[i1])
        c2 = class_label(self.session.assign[i2])

        self._refresh_after_change(i1, i2)
        self.selected_info_label.config(text=f"교체 완료: {n1}({c1}) ↔ {n2}({c2})")
        self.status_var.set(f"Swap 완료({n1} ↔ {n2}): 저장 시 변경된 반과 반 번호가 다시 할당됩니다.")

    def undo_swap(self, index: int):
        reason = self.session.undo_block_reason(index)
        if reason:
            messagebox.showwarning("원복 불가", reason)
            return

        i1, i2, _, _ = self.session.history[index]
        self.session.undo(index)
        n1, n2 = self._student_name(i1), self._student_name(i2)
        self._refresh_after_change(i1, i2)
        self.selected_info_label.config(text="기준 학생을 클릭해 주세요.")
        self.status_var.set(f"원복 완료: {n1} ↔ {n2}")

    def _student_name(self, student_idx: int) -> str:
        return norm_text(self.session.table.value_at(student_idx, "이름"))

    def _refresh_after_change(self, i1: int, i2: int):
        """두 학생의 반 목록과 내역을 갱신하고 후보 선택을 비운다."""
        for c_idx in (self.session.assign[i1], self.session.assign[i2]):
            self._fill_class_tree(c_idx)
        self.selected_student_idx = None
        self.cand_tree.delete(*self.cand_tree.get_children())
        self._refresh_history()

    def _refresh_history(self):
        self.history_panel.show([
            f"{self._student_name(i1)}({class_label(c1)}→{class_label(c2)}) ↔ "
            f"{self._student_name(i2)}({class_label(c2)}→{class_label(c1)})"
            for i1, i2, c1, c2 in self.session.history
        ])

    def save_adjusted_outputs(self):
        if self.session is None or not self.session.assign:
            messagebox.showinfo("안내", "먼저 데이터를 불러오고 반을 조정해 주세요.")
            return

        make_hwpx = self.make_hwpx_var.get()
        # 불러온 반배치 결과 파일과 같은 위치에 새 폴더를 만든다.
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_dir = os.path.join(self.session.result_dir, f"재배치결과_{timestamp}")
        excel_path = os.path.join(out_dir, "반배치_결과_개별조정.xlsx")
        hwpx_paths = None
        if make_hwpx:
            hwpx_paths = {
                "current": os.path.join(out_dir, "반배치_결과_개별조정_현재반_기준.hwpx"),
                "assigned": os.path.join(out_dir, "반배치_결과_개별조정_진급반_기준.hwpx"),
            }

        try:
            os.makedirs(out_dir, exist_ok=True)
            result_obj = self.session.to_result()
            s_name = os.path.basename(self.roster_file_path.get().strip())
            c_name = os.path.basename(self.cond_file_path.get().strip())

            unresolved = write_result_excel(
                excel_path, self.session.table, result_obj, self.session.num_classes, s_name, c_name
            )
            saved_names = [os.path.basename(excel_path)]

            if hwpx_paths:
                for mode in ("current", "assigned"):
                    write_result_hwpx(
                        hwpx_paths[mode], self.session.table, result_obj, self.session.num_classes, group_by=mode
                    )
                    saved_names.append(os.path.basename(hwpx_paths[mode]))

            self.session.mark_saved()
            for c_idx in range(self.session.num_classes):
                self._fill_class_tree(c_idx)

            msg = f"저장 완료 : {out_dir}\n" + "\n".join(f"  - {n}" for n in saved_names)
            if unresolved:
                msg += f"\n  (기피 충돌 {len(unresolved)}건 → '조건검증' 시트 확인)"
            self.status_var.set(msg)
            messagebox.showinfo("저장 완료", msg)
        except Exception as e:
            messagebox.showerror("저장 오류", f"결과 파일 생성 중 오류가 발생했습니다:\n{e}")
