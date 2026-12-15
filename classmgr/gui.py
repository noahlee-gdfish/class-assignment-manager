"""화면 (tkinter GUI)"""

from datetime import datetime
import os
import queue
import threading
import sys

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
except ImportError:  # 화면이 없는 환경(테스트 등)
    tk = filedialog = messagebox = ttk = None

try:
    import winreg
except ImportError:
    winreg = None

from .assignment import assign_classes
from .conditions import load_pair_sheets_from_roster, read_condition_workbook
from .constants import REG_PATH
from .errors import ConditionError
from .excel_writer import write_result_excel
from .file_utils import LOCKED_MSG, is_file_locked
from .hwpx_writer import write_result_hwpx
from .students import load_student_table


class ClassAssignmentApp:

    def __init__(self, root, version="", developer=""):
        self.root = root
        self.version = version
        self.developer = developer
        self.root.title("학급 반 편성 매니저")
        self.root.geometry("720x540")
        self.root.minsize(680, 480)
        self.root.configure(bg="#0D0F12")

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
        count_box = tk.Frame(card, bg="#1A1D24")
        count_box.grid(row=4, column=1, columnspan=2, sticky="w", pady=4)
        tk.Entry(
            count_box, textvariable=self.class_count_var, width=8, font=("맑은 고딕", 10, "bold"),
            justify="center", relief="solid", bd=1, bg="#121418", fg="#F9FAFB",
            insertbackground="#6894C9", highlightthickness=1,
            highlightbackground="#4B5563", highlightcolor="#6894C9",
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
            outer, text="반 편성 실행 및 저장", command=self.run_assignment,
            bg="#2B4C7E", activebackground="#355C96", fg="#F3F4F6", activeforeground="#FFFFFF",
            disabledforeground="#6B7280",
            font=("맑은 고딕", 11, "bold"), relief="flat", bd=0, pady=11, cursor="hand2",
        )
        self.run_btn.bind("<Enter>", lambda _e: self.run_btn.config(bg="#355C96") if self.run_btn["state"] == "normal" else None)
        self.run_btn.bind("<Leave>", lambda _e: self.run_btn.config(bg="#2B4C7E") if self.run_btn["state"] == "normal" else None)
        self.run_btn.pack(fill="x", pady=(14, 10))

        self.progress = ttk.Progressbar(
            outer, style="Dark.Horizontal.TProgressbar", mode="determinate", maximum=100
        )
        self.progress.pack(fill="x", pady=(0, 6))
        ttk.Label(outer, textvariable=self.status_var, style="Status.TLabel", wraplength=660).pack(anchor="w")

        footer_box = tk.Frame(outer, bg="#0D0F12")
        footer_box.pack(side="bottom", fill="x", pady=(8, 0))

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
            parent, textvariable=path_var, relief="solid", bd=1,
            bg="#121418", fg="#F9FAFB", insertbackground="#6894C9",
            highlightthickness=1, highlightbackground="#4B5563", highlightcolor="#6894C9",
            font=("맑은 고딕", 9),
        )
        entry.bind("<Key>", lambda _e: "break")
        entry.grid(row=row_idx, column=1, sticky="ew", pady=5, padx=(0, 8), ipady=4)
        ttk.Button(
            parent, text="파일 찾기", style="Browse.TButton",
            command=lambda: self.browse_file(path_var, filetypes), width=16,
        ).grid(row=row_idx, column=2, pady=5)

    def browse_file(self, path_var, filetypes):
        initial_dir = os.path.dirname(path_var.get()) if path_var.get() else os.getcwd()
        file_path = filedialog.askopenfilename(title="파일 선택", initialdir=initial_dir, filetypes=filetypes)
        if file_path:
            path_var.set(os.path.normpath(file_path))
            self.save_config()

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
            self.run_btn.config(state="normal", bg="#2B4C7E")
        else:
            self.root.after(100, self._poll)