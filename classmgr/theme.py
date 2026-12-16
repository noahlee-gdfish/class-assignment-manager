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
    # 모든 탭의 크기는 같게 두고, 선택한 탭만 색상과 굵은 글씨로 구분한다.
    tab_padding = (12, 5)
    style.configure(
        "TNotebook.Tab",
        background="#1A1D24",
        foreground=fg_secondary,
        padding=tab_padding,
        width=8,  # 굵은 글씨가 되어도 폭이 변하지 않도록 고정
        anchor="center",
        font=("맑은 고딕", 9),
    )
    style.map(
        "TNotebook.Tab",
        background=[("selected", "#2B4C7E")],
        foreground=[("selected", "#FFFFFF")],
        font=[("selected", ("맑은 고딕", 9, "bold"))],
        padding=[("selected", tab_padding)],  # clam 테마의 선택 탭 여백 변경을 막는다.
        expand=[("selected", (0, 0, 0, 0))],
    )
    # 반별 탭(가, 나, 다...)은 반이 많아도 들어가도록 좁게 둔다.
    style.configure("Class.TNotebook.Tab", width=3)


def auto_hide(scrollbar):
    """스크롤이 필요할 때만 스크롤바를 보여주는 콜백. 스크롤바는 grid로 먼저 배치해 둔다."""

    def update(first, last):
        if float(first) <= 0.0 and float(last) >= 1.0:
            scrollbar.grid_remove()
        else:
            scrollbar.grid()
        scrollbar.set(first, last)

    return update


def create_scrollable_treeview(parent, columns: list[tuple[str, str, int]], height: int = 16):
    """필요할 때만 보이는 가로·세로 스크롤바가 연결된 Treeview를 생성하고 (tree, container)를 돌려준다."""
    container = ttk.Frame(parent, style="Card.TFrame")
    container.pack(fill="both", expand=True)
    container.rowconfigure(0, weight=1)
    container.columnconfigure(0, weight=1)

    col_ids = [c_id for c_id, _, _ in columns]
    tree = ttk.Treeview(container, columns=col_ids, show="headings", height=height)
    vsb = ttk.Scrollbar(container, orient="vertical", command=tree.yview)
    hsb = ttk.Scrollbar(container, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=auto_hide(vsb), xscrollcommand=auto_hide(hsb))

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
