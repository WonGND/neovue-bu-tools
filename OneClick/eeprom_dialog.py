"""Tool A EEPROM 번지표 편집 창 (모델 코드별 번지 · 값 형식을 툴 안에서 추가·수정·삭제)"""
from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk

import eeprom
import ui_style as ui

T = ui.T
FORMAT_LABELS = {"auto": "자동 판단", "hex": "Hex (그대로)", "dec": "10진수 → Hex 변환"}
LABEL_FORMATS = {v: k for k, v in FORMAT_LABELS.items()}


class EepromDialog(tk.Toplevel):
    """저장하면 saved = True. info = 지금 고른 색좌표 파일의 모델 코드·EEPROM 번지 (eeprom.file_info)"""

    def __init__(self, root, path, info: dict):
        super().__init__(root)
        self.title("EEPROM 번지표")
        self.configure(bg=T["app"])
        self.transient(root)
        ui.fit_window(self, 640, 480, 560, 400)
        ui.apply_icon(self)
        self.path, self.info = path, info
        self.table = eeprom.load_table(path)
        self.saved = False
        self.var_code, self.var_addr = tk.StringVar(), tk.StringVar()
        self.var_fmt = tk.StringVar(value=FORMAT_LABELS["auto"])
        self._build()
        self._render()
        missing = eeprom.missing_models(info, self.table)
        if missing:                                  # 번지는 추측하지 않고 모델 코드만 채움
            self.var_code.set(missing[0])
        self.grab_set()

    def _build(self):
        bar = ttk.Frame(self, padding=(14, 10), style="Header.TFrame")
        bar.pack(fill="x", side="bottom")
        ttk.Button(bar, text="취소", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(bar, text="저장", command=self.save).pack(side="right")
        ttk.Label(bar, text="번지표에 없는 모델은 EEPROM 값을 비워 둡니다", style="HeadInfo.TLabel").pack(side="left")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        form = ttk.Frame(body)
        form.pack(fill="x", side="bottom", pady=(10, 0))
        codes = self.info["codes"] or sorted(self.table)
        for col, (text, var, values, width) in enumerate((
                ("모델 코드", self.var_code, codes, 18),
                ("번지", self.var_addr, [str(a) for a in self.info["addresses"]], 8),
                ("값 형식", self.var_fmt, list(FORMAT_LABELS.values()), 18))):
            ttk.Label(form, text=text).grid(row=0, column=col, sticky="w", padx=(0, 8))
            cmb = ttk.Combobox(form, textvariable=var, values=values, width=width,
                               state="readonly" if var is self.var_fmt else "normal")
            cmb.grid(row=1, column=col, sticky="ew", padx=(0, 8))
            if var is self.var_addr:
                self.cmb_addr = cmb
        ttk.Button(form, text="추가 · 수정", command=self.apply_row).grid(row=1, column=3, padx=(0, 6))
        ttk.Button(form, text="삭제", command=self.delete_row).grid(row=1, column=4)
        form.columnconfigure(0, weight=1)
        self.tv = ttk.Treeview(body, columns=("addr", "fmt"), show="tree headings", selectmode="browse")
        for col, text, width in (("#0", "모델 코드", 220), ("addr", "번지", 90), ("fmt", "값 형식", 200)):
            self.tv.heading(col, text=text)
            self.tv.column(col, width=width, anchor="w")
        self.tv.pack(fill="both", expand=True)
        self.tv.bind("<<TreeviewSelect>>", lambda _e: self._fill_form())

    def _render(self):
        self.tv.delete(*self.tv.get_children())
        for code, item in sorted(self.table.items()):
            self.tv.insert("", "end", iid=code, text=code, values=(item["address"], FORMAT_LABELS[item["format"]]))

    def _fill_form(self):
        sel = self.tv.selection()
        if sel:
            item = self.table[sel[0]]
            self.var_code.set(sel[0])
            self.var_addr.set(str(item["address"]))
            self.var_fmt.set(FORMAT_LABELS[item["format"]])

    def select(self, code: str):
        self.tv.selection_set(code)
        self._fill_form()

    def apply_row(self) -> bool:
        code, addr = self.var_code.get().strip().upper(), self.var_addr.get().strip()
        if not eeprom.valid_code(code):
            messagebox.showwarning("EEPROM 번지표", f"모델 코드를 확인해 주세요: {code or '(빈 칸)'}\n예: VMA129BLAC01", parent=self)
            return False
        if not addr.isdecimal() or int(addr) > eeprom.MAX_ADDRESS:
            messagebox.showwarning("EEPROM 번지표", f"번지는 0~{eeprom.MAX_ADDRESS} 숫자로 입력해 주세요.", parent=self)
            return False
        self.table = {**self.table, code: {"address": int(addr), "format": LABEL_FORMATS[self.var_fmt.get()]}}
        self._render()
        return True

    def delete_row(self):
        code = self.var_code.get().strip().upper()
        if code not in self.table:
            messagebox.showinfo("EEPROM 번지표", "지울 모델을 표에서 골라 주세요.", parent=self)
            return
        self.table = {k: v for k, v in self.table.items() if k != code}
        self.var_code.set("")
        self.var_addr.set("")
        self._render()

    def save(self):
        typed = self.var_code.get().strip() and self.var_addr.get().strip()
        if typed and not self.apply_row():           # 적어 놓고 '추가 · 수정'을 안 눌렀을 때도 반영
            return
        try:
            eeprom.save_table(self.path, self.table)
        except (OSError, ValueError) as exc:
            messagebox.showerror("EEPROM 번지표", ui.friendly_error(exc), parent=self)
            return
        self.saved = True
        self.destroy()
