"""NEOVUE BU DATA 정리 (Tool B) 화면 — v0.9.0: OneClick(Tool A)과 같은 화면 · 로그 · 저장 방식"""
from __future__ import annotations

import json
import os
import queue
import sys
import threading
from datetime import datetime
from pathlib import Path

if getattr(sys, "frozen", False):
    bundled_base = Path(getattr(sys, "_MEIPASS", ""))
    if bundled_base and (bundled_base / "tkinter").exists():
        sys.path.insert(0, str(bundled_base))

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

_HERE = Path(__file__).resolve().parent
for _p in (_HERE.parent / "common", _HERE / "common", _HERE):
    if _p.exists() and str(_p) not in sys.path:
        sys.path.insert(0, str(_p))
import batch  # noqa: E402
import bu_image_inputs as inputs  # noqa: E402
import ui_style as ui  # noqa: E402

VERSION = "v0.9.3"
APP_TITLE = f"NEOVUE_BU_DATA_정리_{VERSION}"
SETTINGS_FILENAME = "neovue_bu_data_settings.json"
LOG_FILENAME = "NEOVUE_BU_DATA_정리_log.txt"
BATCH_TEXT = "여러 날짜 연속 정리 (폴더에서 날짜 선택)"
STOP_TEXT = "정리 중지"
POLL_MS = 80
MAX_PADDING = 500
DEFAULTS = {"image_root": "", "data_root": "", "save_dir": "", "auto": ["data"],
            "default_threshold": 12, "default_padding": 20, "make_capability": True}
T = ui.T
HELP = [
    ("이 툴이 하는 일", ["Lot ID 폴더별 BU/WU 이미지의 배경을 잘라내고, 측정 CSV의 BU/WU 값·판정과 함께 엑셀로 정리합니다.",
                     "공정능력(Cp/Cpk) 시트도 같이 만듭니다. 원본 이미지는 읽기만 합니다."]),
    ("순서", ["① 'BU Image 폴더' 찾기 → 같은 날짜의 측정 데이터와 저장 폴더가 자동으로 채워짐 (날짜 폴더를 골라도 됨)",
            "② 파란 'BU Image 정리 시작' → 버튼이 채워지며 진행률 표시 → '결과 파일 열기'",
            "다른 날짜를 고르면 측정 데이터·저장 폴더도 그 날짜로 바뀜 (처리 로그에 표시)"]),
    ("여러 날짜", ["'여러 날짜 연속 정리' → 월 폴더 선택 → 날짜 체크 → 시작. 결과는 각 날짜 폴더에 저장",
               "한 날짜가 끝날 때마다 로그·알림음으로 알리고, 실패한 날짜는 건너뛰어 마지막에 모아서 보여 줌"]),
    ("결과", ["엑셀: 저장 폴더의 'BU_Image 정리_날짜_시간.xlsx' (실행할 때마다 새 파일)",
            "시트: NG(규격 미달만 이미지와 함께) · 결과 · 공정능력 · 누락(측정값·이미지 짝이 안 맞는 LotID)",
            "잘린 이미지: BU Image 옆 'BU_Image 정리_이미지' 폴더 (다음 실행 때 바뀐 것만 다시 자름)"]),
    ("숫자 칸", ["배경 제거 기준(기본 12): 이보다 어두운 픽셀을 배경(검정)으로 봄. 크게 하면 어두운 테두리까지 잘림",
              "여백(기본 20px): 잘라낸 제품 둘레에 남기는 여백"]),
    ("자주 나는 문제", ["Lot ID 폴더가 0개로 나오면 한 단계 위·아래 폴더를 골랐는지 확인",
                   "WU -100(측정 이상값)은 Cp/Cpk에서 자동 제외되고 시트 4행에 표시"]),
]


def get_pipeline():
    """무거운 모듈(numpy · openpyxl)은 실행할 때만 불러옴 (시작 속도)"""
    from BU_organize_one_click_v05 import PipelineCancelled, run_pipeline
    return PipelineCancelled, run_pipeline


def app_base_dir() -> Path:
    return Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else _HERE


class BUImageApp:
    def __init__(self, root):
        self.root = root
        root.title(f"{APP_TITLE} {ui.AUTHOR}")
        ui.fit_window(root, 900, 900, 720, 560)
        ui.apply_icon(root)
        self.style, self.font = ui.setup_style(root)
        ui.release_caret(root)
        self.last_saved_file = None
        self.running, self._cancel = False, threading.Event()
        self._events: queue.Queue = queue.Queue()      # 작업 스레드 → 화면 (Tk는 화면 스레드에서만)
        self.settings_path = app_base_dir() / SETTINGS_FILENAME
        self.log_path = app_base_dir() / LOG_FILENAME
        self.settings = self._load_settings()
        self._auto = frozenset(self.settings["auto"])
        self.status = tk.StringVar(value="대기 중")
        self.setup_ui()
        self.log("프로그램이 시작되었습니다.")
        self._show_note(inputs.mismatch_note(self._state()), log=True)
        self._poll()

    # ---- 설정
    def _load_settings(self) -> dict:
        try:
            loaded = json.loads(self.settings_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            loaded = {}
        return {k: loaded.get(k, v) for k, v in DEFAULTS.items()} if isinstance(loaded, dict) else dict(DEFAULTS)

    def _save_settings(self, numbers: tuple[int, int] | None = None):
        s = self._state()
        self.settings = {**self.settings, "image_root": s["image"], "data_root": s["data"], "save_dir": s["save_dir"],
                         "auto": sorted(self._auto), "make_capability": bool(self.var_cpk.get())}
        if numbers:
            self.settings = {**self.settings, "default_threshold": numbers[0], "default_padding": numbers[1]}
        try:
            self.settings_path.write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding="utf-8")
        except OSError:
            pass

    # ---- 화면 (OneClick과 같은 배치)
    def _path_row(self, parent, row, label, command):
        ttk.Label(parent, text=label, style="Cap.TLabel").grid(row=row, column=0, sticky="w", pady=4)
        ent = ttk.Entry(parent)
        ent.grid(row=row, column=1, sticky="ew", padx=(10, 6), pady=4)
        ttk.Button(parent, text="찾기", command=command, width=7).grid(row=row, column=2, pady=4)
        ui.show_tail(ent)
        return ent

    def _number_row(self, parent, row, label, note, var):
        ttk.Label(parent, text=label, style="Cap.TLabel").grid(row=row, column=0, sticky="w", pady=3)
        ttk.Entry(parent, textvariable=var, width=7, justify="center").grid(row=row, column=1, sticky="w", padx=(10, 8), pady=3)
        ttk.Label(parent, text=note, style="Note.TLabel").grid(row=row, column=2, sticky="w")

    def setup_ui(self):
        hdr = ui.header(self.root, APP_TITLE, self.font)
        ui.help_button(hdr, lambda: ui.show_help(self.root, APP_TITLE, HELP, app_base_dir()))
        ttk.Label(hdr, textvariable=self.status, style="HeadStatus.TLabel").pack(side="right", padx=(0, 6))
        scroll = ui.ScrollFrame(self.root)
        scroll.pack(fill="both", expand=True)
        body = ttk.Frame(scroll.body, padding=(14, 8))
        body.pack(fill="both", expand=True)
        self._build_inputs(body)
        self._build_options(body)
        self.btn_run = ui.ProgressButton(body, self.start_process, self.font, idle="▶  BU Image 정리 시작",
                                         running="정리 중", done="✓  정리 완료", bg=T["app"])
        self.btn_run.pack(fill="x", pady=(0, 6))
        self.btn_batch = ttk.Button(body, text=BATCH_TEXT, command=self.start_batch)
        self.btn_batch.pack(fill="x", pady=(0, 10))
        self._build_log(body)

    def _build_inputs(self, body):
        c1, _ = ui.card(body, "① 입력 폴더", "BU Image를 고르면 같은 날짜의 측정 데이터를 자동으로 찾아 채움")
        g = ttk.Frame(c1, style="Card.TFrame")
        g.pack(fill="x", pady=(8, 0))
        self.ent_image = self._path_row(g, 0, "BU Image 폴더", self.browse_image)
        self.ent_data = self._path_row(g, 1, "측정 데이터 (LMK6)", self.browse_data)
        self.ent_save = self._path_row(g, 2, "저장 폴더", self.browse_save)
        for ent, key in ((self.ent_image, "image_root"), (self.ent_data, "data_root"), (self.ent_save, "save_dir")):
            ent.insert(0, self.settings[key])
        g.columnconfigure(1, weight=1)
        self.lbl_note = tk.Label(c1, text="", fg=T["warn_fg"], bg=T["warn"], anchor="w", justify="left", padx=8, pady=3,
                                 wraplength=800, font=(self.font, 9, "bold"))

    def _build_options(self, body):
        c2, _ = ui.card(body, "② 분석 옵션")
        opt = ttk.Frame(c2, style="Card.TFrame")
        opt.pack(fill="x", pady=(8, 0))
        self.var_cpk = tk.BooleanVar(value=bool(self.settings["make_capability"]))
        ttk.Checkbutton(opt, text="공정능력(Cp/Cpk) 시트 생성  —  측정 CSV 전체 기준 + 이미지 정리본 표시",
                        variable=self.var_cpk).grid(row=0, column=0, columnspan=3, sticky="w", pady=2)
        self.var_threshold = tk.StringVar(value=str(self.settings["default_threshold"]))
        self.var_padding = tk.StringVar(value=str(self.settings["default_padding"]))
        self._number_row(opt, 1, "배경 제거 기준", "밝기 0~255 · 기본 12 · 이보다 어두우면 배경으로 보고 잘라냄", self.var_threshold)
        self._number_row(opt, 2, "자른 뒤 여백", "px · 기본 20 · 제품 둘레에 남길 여백", self.var_padding)
        opt.columnconfigure(2, weight=1)

    def _build_log(self, body):
        c3, t3 = ui.card(body, "③ 결과 · 처리 로그", fill="both", expand=True)
        self.btn_open_d = ttk.Button(t3, text="폴더 열기", state="disabled", command=self.open_last_folder)
        self.btn_open_d.pack(side="right", padx=(6, 0))
        self.btn_open_f = ttk.Button(t3, text="결과 파일 열기", state="disabled", command=self.open_last_file)
        self.btn_open_f.pack(side="right")
        self.result_var = tk.StringVar(value="결과 파일: 아직 생성되지 않음")
        ttk.Label(c3, textvariable=self.result_var, style="File.TLabel").pack(anchor="w", pady=(8, 6))
        wrap = ttk.Frame(c3, style="Panel.TFrame", padding=1)
        wrap.pack(fill="both", expand=True)
        self.txt_log = scrolledtext.ScrolledText(wrap, height=8, state="disabled", font=("Consolas", 10),
                                                 bg=T["log_bg"], fg=T["log_fg"], insertbackground=T["log_fg"],
                                                 relief="flat", borderwidth=8)
        self.txt_log.pack(fill="both", expand=True)

    # ---- 로그 · 작업 스레드에서 온 일 처리
    def log(self, msg):
        """어느 스레드에서 불러도 됨 (작업 스레드면 화면 스레드로 넘김)"""
        if threading.current_thread() is threading.main_thread():
            self._append_log(msg)
        else:
            self._post(self._append_log, msg)

    def _append_log(self, msg):
        now = datetime.now()
        self.txt_log.config(state="normal")
        self.txt_log.insert(tk.END, f"[{now:%H:%M:%S}] {msg}\n")
        self.txt_log.see(tk.END)
        self.txt_log.config(state="disabled")
        try:
            with self.log_path.open("a", encoding="utf-8") as f:
                f.write(f"[{now:%Y-%m-%d %H:%M:%S}] {msg}\n")
        except OSError:
            pass

    def _post(self, fn, *args):
        self._events.put((fn, args))

    def _poll(self):
        while True:
            try:
                fn, args = self._events.get_nowait()
            except queue.Empty:
                break
            fn(*args)
        self.root.after(POLL_MS, self._poll)

    # ---- 폴더 고르기
    def _state(self) -> dict:
        return {"image": self.ent_image.get().strip(), "data": self.ent_data.get().strip(),
                "save_dir": self.ent_save.get().strip(), "auto": self._auto}

    @staticmethod
    def _set(entry, value):
        ui.set_entry(entry, value)

    def _show_note(self, text, log=False):
        if text:
            self.lbl_note.config(text=text)
            self.lbl_note.pack(fill="x", pady=(6, 0))
            if log:
                self.log(text)
        else:
            self.lbl_note.pack_forget()

    def _apply(self, new, lines):
        self._auto = new["auto"]
        for ent, key in ((self.ent_image, "image"), (self.ent_data, "data"), (self.ent_save, "save_dir")):
            if ent.get().strip() != new[key]:
                self._set(ent, new[key])
        for line in lines:
            self.log(line)
        self._show_note(" ".join(ln for ln in lines if ln.startswith("⚠")))
        self._save_settings()
        image, data = new["image"], new["data"]
        if image:
            threading.Thread(target=lambda: self.log("폴더 확인: " + inputs.folder_summary(image, data)), daemon=True).start()

    def browse_image(self):
        p = filedialog.askdirectory(title="BU Image 폴더 선택 (날짜 폴더를 골라도 됩니다)",
                                    initialdir=os.path.dirname(self.ent_image.get().strip()) or None)
        if p:
            self._apply(*inputs.select_image(self._state(), p))

    def browse_data(self):
        p = filedialog.askdirectory(title="측정 데이터 폴더 선택 (LMK6DataLog.csv가 있는 곳)",
                                    initialdir=self.ent_data.get().strip() or None)
        if p:
            self._apply(*inputs.select_data(self._state(), p))

    def browse_save(self):
        p = filedialog.askdirectory(title="저장 폴더 선택", initialdir=self.ent_save.get().strip() or None)
        if p:
            self._set(self.ent_save, p)
            self._save_settings()
            self.log(f"저장 폴더를 직접 설정했습니다: {p}")

    # ---- 실행
    def _numbers(self) -> tuple[int, int] | None:
        t, p = self.var_threshold.get().strip(), self.var_padding.get().strip()
        if not (t.isdecimal() and int(t) <= 255):
            messagebox.showwarning("알림", "배경 제거 기준은 0~255 숫자로 입력해 주세요. (기본 12)")
            return None
        if not (p.isdecimal() and int(p) <= MAX_PADDING):
            messagebox.showwarning("알림", f"자른 뒤 여백은 0~{MAX_PADDING} 숫자로 입력해 주세요. (기본 20)")
            return None
        return int(t), int(p)

    def start_process(self):
        if self.running:
            return
        s = self._state()
        for label, path in (("BU Image 폴더", s["image"]), ("측정 데이터 폴더", s["data"]), ("저장 폴더", s["save_dir"])):
            if not path:
                messagebox.showwarning("알림", f"{label}를 지정해 주세요.")
                return
            if not os.path.isdir(path):
                messagebox.showwarning("알림", f"{label}가 없습니다.\n{path}\n\n→ '찾기'로 다시 골라 주세요.")
                return
        numbers = self._numbers()
        if numbers is None:
            return
        self._save_settings(numbers)
        self._show_note(inputs.mismatch_note(s), log=True)
        day = {"name": os.path.basename(os.path.dirname(s["image"])), "folder": s["save_dir"], "image": s["image"], "data": s["data"]}
        self._begin("처리 중")
        threading.Thread(target=self._run_single, args=(day, numbers, bool(self.var_cpk.get())), daemon=True).start()

    def _begin(self, status):
        self.running = True
        self._cancel.clear()
        self.btn_run.start()
        self.btn_batch.config(text=STOP_TEXT, state="normal")
        self.status.set(status)

    def _run_day(self, day, numbers, make_cpk, progress) -> dict:
        """한 날짜 실행. 실패해도 예외 대신 결과로 돌려줌 (연속 정리에서 다음 날짜 계속)"""
        result = {"name": day["name"], "ok": False, "out": None, "error": "", "cancelled": False}
        try:
            cancelled, run_pipeline = get_pipeline()
        except Exception as exc:
            self.log(f"❌ 에러: {exc}")
            return {**result, "error": ui.friendly_error(exc)}
        try:
            res = run_pipeline(Path(day["image"]), Path(day["data"]), *numbers, cancel_check=self._cancel.is_set,
                               make_capability=make_cpk, save_dir=Path(day["folder"]), log=self.log, progress=progress)
            return {**result, "ok": True, "out": str(res["excel_path"])}
        except cancelled as exc:
            self.log(str(exc))
            return {**result, "error": "중지됨", "cancelled": True}
        except Exception as exc:
            self.log(f"❌ 에러: {exc}")
            return {**result, "error": ui.friendly_error(exc)}

    def _run_single(self, day, numbers, make_cpk):
        r = self._run_day(day, numbers, make_cpk, lambda p, t: self._post(self.btn_run.progress, p, t))
        self._post(self._single_done, r)

    def _single_done(self, r):
        self._show_result(r)
        self._finish(r["ok"], "완료" if r["ok"] else ("중지됨" if r["cancelled"] else "오류"))
        if r["error"] and not r["cancelled"]:
            messagebox.showerror("오류", r["error"])

    def _show_result(self, r, prefix=""):
        if not r["out"]:
            return
        self.last_saved_file = r["out"]
        self.result_var.set(f"결과 파일: {prefix}{os.path.basename(r['out'])}")
        for b in (self.btn_open_f, self.btn_open_d):
            b.config(state="normal")

    def _finish(self, ok, status):
        self.running = False
        self.btn_run.finish(ok)
        self.btn_batch.config(text=BATCH_TEXT, state="normal")
        self.status.set(status)

    # ---- 여러 날짜 연속 정리 · 중지
    def start_batch(self):
        if self.running:
            self.stop()
            return
        day = os.path.dirname(self.ent_image.get().strip())
        dlg = batch.BatchDialog(self.root, os.path.dirname(day) if day else "", inputs.scan_days)
        self.root.wait_window(dlg)
        if dlg.result:
            self.run_days(dlg.result)

    def stop(self):
        self._cancel.set()
        self.btn_batch.config(text="중지하는 중…", state="disabled")
        self.log("중지 요청: 하던 작업을 안전하게 멈춥니다.")

    def run_days(self, days):
        numbers = self._numbers()
        if numbers is None:
            return
        self._save_settings(numbers)
        self._begin(f"연속 정리 0/{len(days)}")
        self.log(f"여러 날짜 연속 정리 시작: {len(days)}일")
        threading.Thread(target=self._run_batch, args=(days, numbers, bool(self.var_cpk.get())), daemon=True).start()

    def _run_batch(self, days, numbers, make_cpk):
        results = batch.run_days(
            days, lambda day, step: self._run_day(day, numbers, make_cpk, step), self.log, stop=self._cancel.is_set,
            on_day=lambda i, n, r: self._post(self._day_done, i, n, r),
            progress=lambda p, t: self._post(self.btn_run.progress, p, t))
        self._post(self._batch_done, results, len(days))

    def _day_done(self, i, n, r):
        text = "정리 완료" if r["ok"] else f"확인 필요: {r['error'].splitlines()[0]}"
        self.log(f"🔔 [{i}/{n}] {r['name']} {text}")
        self.status.set(f"연속 정리 {i}/{n} · {r['name']} {'완료' if r['ok'] else '확인 필요'}")
        self.root.bell()
        self._show_result(r, f"{r['name']} / ")

    def _batch_done(self, results, total):
        bad = [r for r in results if not r["ok"]]
        good = len(results) - len(bad)
        self._finish(good == total, f"연속 정리 {good}/{total} 완료")
        self.log(f"여러 날짜 연속 정리 끝: 완료 {good}일 · 확인 필요 {len(bad)}일 · 실행 안 함 {total - len(results)}일")
        failed = [r for r in bad if not r["cancelled"]]
        if failed:
            messagebox.showwarning("연속 정리", "확인이 필요한 날짜가 있습니다.\n\n"
                                   + "\n".join(f"• {r['name']}: {r['error'].splitlines()[0]}" for r in failed))

    # ---- 결과 열기
    def open_last_file(self):
        if self.last_saved_file:
            self._open(self.last_saved_file)

    def open_last_folder(self):
        if self.last_saved_file:
            self._open(os.path.dirname(self.last_saved_file))

    @staticmethod
    def _open(path):
        try:
            ui.open_path(path)
        except OSError as exc:
            messagebox.showerror("열기 실패", ui.friendly_error(exc))


def main() -> None:
    root = tk.Tk()
    BUImageApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
