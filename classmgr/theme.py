"""색상·스타일과 공용 위젯"""

import tkinter as tk
from tkinter import ttk


def setup_styles(root):
    style = ttk.Style(root)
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


def create_scrollable_treeview(parent, columns: list[tuple[str, str, int]], height: int = 16):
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


def action_button(parent, text, command, padx=None, pady=5):
    """파란색 실행 버튼 (pack/grid는 호출하는 쪽에서 한다)."""
    options = {} if padx is None else {"padx": padx}
    return tk.Button(
        parent,
        text=text,
        command=command,
        bg="#2B4C7E",
        activebackground="#355C96",
        fg="#F3F4F6",
        activeforeground="#FFFFFF",
        font=("맑은 고딕", 9, "bold"),
        relief="flat",
        pady=pady,
        cursor="hand2",
        **options,
    )
