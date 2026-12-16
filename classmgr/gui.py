"""메인 창과 반편성 탭 화면"""

import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from .adjust_tab import IndividualAdjustTab
from .file_utils import LOCKED_MSG, is_file_locked
from .runner import run_job
from .settings import build_output_paths, load_config, save_config
from .theme import setup_styles


class ClassAssignmentApp:
    def __init__(self, root, version="", developer=""):
        self.root = root
        self.version = version
        self.developer = developer
        self.root.title("학급 반 편성 매니저")
        width = min(1460, self.root.winfo_screenwidth() - 20)  # 작은 화면에서는 화면 폭에 맞춘다.
        self.root.geometry(f"{width}x680")
        self.root.minsize(min(1280, width), 580)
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

        setup_styles(self.root)
        self.load_saved_config()
        self.create_widgets()

    def load_saved_config(self):
        config = load_config()
        if not config:
            return
        s_path = config["student_file"]
        b_path = config["basic_cond_file"]
        c_cnt = config["class_count"].strip()
        if s_path and os.path.isfile(s_path):
            self.student_file_path.set(os.path.normpath(s_path))
        if b_path and os.path.isfile(b_path) and b_path.lower().endswith((".xlsx", ".xlsm")):
            self.basic_cond_path.set(os.path.normpath(b_path))
        if c_cnt.isdigit() and int(c_cnt) > 0:
            self.class_count_var.set(c_cnt)
        self.neis_easyedu_var.set(config["easyedu"].strip() in ("1", "true", "True"))

    def save_config(self):
        save_config(
            {
                "student_file": self.student_file_path.get().strip(),
                "basic_cond_file": self.basic_cond_path.get().strip(),
                "class_count": self.class_count_var.get().strip(),
                "easyedu": "1" if self.neis_easyedu_var.get() else "0",
            }
        )

    def create_widgets(self):
        outer = ttk.Frame(self.root, style="App.TFrame", padding=(18, 14))
        outer.pack(fill="both", expand=True)

        ttk.Label(outer, text="학급 반 편성 매니저", style="Title.TLabel").pack(anchor="w")

        # 하단 표시는 탭보다 먼저 배치해야 창이 낮아도 가려지지 않는다.
        footer_box = tk.Frame(outer, bg="#0D0F12")
        footer_box.pack(side="bottom", fill="x", pady=(6, 0))

        tk.Label(
            footer_box,
            text=f"개발자 : {self.developer} | 버전 : v{self.version}",
            bg="#0D0F12",
            fg="#9CA3AF",
            font=("맑은 고딕", 9),
        ).pack(anchor="e", pady=0)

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

        out_dir, save_path, hwpx_paths = build_output_paths(s_path, make_hwpx)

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
            target=run_job,
            args=(self.msg_queue, self._wait_retry, s_path, b_path, num_classes, out_dir, save_path, hwpx_paths),
            daemon=True,
        ).start()
        self.root.after(100, self._poll)

    def _wait_retry(self) -> bool:
        """작업 스레드에서 호출: _poll이 사용자에게 물어볼 때까지 기다린다."""
        self.retry_event.wait()
        self.retry_event.clear()
        return self.retry_answer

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
