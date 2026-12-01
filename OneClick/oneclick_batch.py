"""Tool A '여러 날짜 연속 정리' 선택 창"""
from __future__ import annotations

import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import oneclick_inputs as inputs
import ui_style as ui

T = ui.T


class BatchDialog(tk.Toplevel):
    """상위 폴더를 고르면 날짜 폴더를 찾아 보여 주고, 체크한 날짜 목록을 result로 돌려줌 (취소 = None)"""

    def __init__(self, root, start_dir: str, font: str):
        super().__init__(root)
        self.title("여러 날짜 연속 정리")
        self.configure(bg=T["app"])
        self.transient(root)
        ui.fit_window(self, 720, 560, 560, 420)
        ui.apply_icon(self)
        self.result = None
        self.days, self.checked = [], set()
        self.root_dir = start_dir
        self._build(font)
        if start_dir:
            self.load(start_dir)
        self.grab_set()

    def _build(self, font):
        bar = ttk.Frame(self, padding=(14, 10), style="Header.TFrame")
        bar.pack(fill="x", side="bottom")
        self.count = ttk.Label(bar, text="", style="HeadInfo.TLabel")
        self.count.pack(side="left")
        ttk.Button(bar, text="취소", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bar, text="선택한 날짜 정리 시작", command=self.accept).pack(side="right")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        top = ttk.Frame(body)
        top.pack(fill="x")
        self.path = ttk.Label(top, text="월 폴더(예: 11월)를 고르세요", wraplength=520)
        self.path.pack(side="left", fill="x", expand=True)
        ttk.Button(top, text="폴더 찾기", command=self.browse).pack(side="right")
        tools = ttk.Frame(body)
        tools.pack(fill="x", pady=(8, 4))
        for text, pick in (("아직 안 한 날짜만", lambda d: d["ready"] and not d["done"]),
                           ("전체 선택", lambda d: d["ready"]), ("선택 해제", lambda d: False)):
            ttk.Button(tools, text=text, command=lambda p=pick: self.check(p)).pack(side="left", padx=(0, 6))
        wrap = ttk.Frame(body)
        wrap.pack(fill="both", expand=True)
        self.tv = ttk.Treeview(wrap, columns=("state", "note"), show="tree headings", selectmode="none")
        for col, text, width in (("#0", "날짜 폴더", 230), ("state", "상태", 110), ("note", "비고", 300)):
            self.tv.heading(col, text=text)
            self.tv.column(col, width=width, anchor="w")
        self.tv.tag_configure("off", foreground=T["sub"])
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tv.pack(side="left", fill="both", expand=True)
        self.tv.bind("<Button-1>", self._click)

    def browse(self):
        p = filedialog.askdirectory(parent=self, title="날짜 폴더들이 들어 있는 상위 폴더", initialdir=self.root_dir or None)
        if p:
            self.load(p)

    def load(self, folder: str):
        self.root_dir = folder
        self.path.configure(text=folder)
        self.days = inputs.scan_days(folder) if os.path.isdir(folder) else []
        self.check(lambda d: d["ready"] and not d["done"])

    def check(self, pick):
        self.checked = {i for i, d in enumerate(self.days) if pick(d)}
        self._render()

    def _click(self, e):
        iid = self.tv.identify_row(e.y)
        if iid and self.days[int(iid)]["ready"]:
            self.checked = self.checked ^ {int(iid)}
            self._render()
        return "break"

    def _render(self):
        top = self.tv.yview()[0]
        self.tv.delete(*self.tv.get_children())
        for i, d in enumerate(self.days):
            mark = "☑" if i in self.checked else ("☐" if d["ready"] else "－")
            state = "정리됨" if d["done"] else ("대기" if d["ready"] else "파일 확인")
            self.tv.insert("", "end", iid=str(i), text=f"{mark}  {d['name']}", values=(state, d["note"]),
                           tags=() if d["ready"] else ("off",))
        self.tv.yview_moveto(top)
        self.count.configure(text=f"날짜 폴더 {len(self.days)}개 · 선택 {len(self.checked)}개")

    def accept(self):
        if not self.checked:
            messagebox.showinfo("연속 정리", "정리할 날짜를 하나 이상 선택해 주세요.", parent=self)
            return
        self.result = [d for i, d in enumerate(self.days) if i in self.checked]
        self.destroy()
