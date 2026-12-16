"""개별조정 탭의 Swap 내역 패널"""

import tkinter as tk
from tkinter import ttk

from .theme import auto_hide

_BG = "#121418"


class HistoryPanel(ttk.Frame):
    """Swap 내역을 누적해서 보여주고, 항목마다 [원복] 버튼을 둔다."""

    def __init__(self, parent, on_undo, width: int = 310):
        super().__init__(parent, style="Card.TFrame", padding=8)
        self.on_undo = on_undo

        ttk.Label(self, text="Swap 내역", style="Section.TLabel").pack(anchor="w", pady=(0, 6))
        body = tk.Frame(self, bg=_BG)
        body.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(body, width=width, height=100, bg=_BG, highlightthickness=0)
        vsb = ttk.Scrollbar(body, orient="vertical", command=self.canvas.yview)
        hsb = ttk.Scrollbar(body, orient="horizontal", command=self.canvas.xview)
        body.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.canvas.configure(yscrollcommand=auto_hide(vsb), xscrollcommand=auto_hide(hsb))

        self.rows = tk.Frame(self.canvas, bg=_BG)
        self.window = self.canvas.create_window(0, 0, window=self.rows, anchor="nw")
        self.rows.bind("<Configure>", lambda _e: self._fit_rows())
        self.canvas.bind("<Configure>", lambda _e: self._fit_rows())

        # 마우스가 패널 위에 있을 때만 휠 스크롤을 연결한다.
        self.bind("<Enter>", lambda _e: self.bind_all("<MouseWheel>", self._on_wheel))
        self.bind("<Leave>", lambda _e: self.unbind_all("<MouseWheel>"))

    def _fit_rows(self):
        """항목 폭을 패널에 맞추되, 내용이 더 길면 가로 스크롤이 되도록 그 길이를 유지한다."""
        width = max(self.canvas.winfo_width(), self.rows.winfo_reqwidth())
        self.canvas.itemconfigure(self.window, width=width)
        self.canvas.configure(scrollregion=(0, 0, width, self.rows.winfo_reqheight()))

    def _on_wheel(self, event):
        if self.rows.winfo_height() > self.canvas.winfo_height():
            self.canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")

    def show(self, texts: list[str]):
        """texts는 오래된 순서. 화면에는 최근 내역이 위에 오도록 그린다."""
        for child in self.rows.winfo_children():
            child.destroy()

        for idx in reversed(range(len(texts))):
            row = tk.Frame(self.rows, bg="#1A1D24", padx=8, pady=6)
            row.pack(fill="x", pady=(0, 4))
            tk.Button(
                row,
                text="원복",
                command=lambda i=idx: self.on_undo(i),
                bg="#2B4C7E",
                activebackground="#355C96",
                fg="#F3F4F6",
                activeforeground="#FFFFFF",
                font=("맑은 고딕", 9),
                relief="flat",
                padx=8,
                cursor="hand2",
            ).pack(side="right", padx=(8, 0))
            tk.Label(
                row,
                text=f"{idx + 1}. {texts[idx]}",
                bg="#1A1D24",
                fg="#F3F4F6",
                font=("맑은 고딕", 9),
                justify="left",
                anchor="w",
            ).pack(side="left", fill="x")

        if not texts:
            self.rows.configure(height=1)  # 모두 원복하면 빈 높이로 되돌린다.
        self.canvas.xview_moveto(0)
        self.canvas.yview_moveto(0)
