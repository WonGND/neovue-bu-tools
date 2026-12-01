import json
import os
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

# 공용 모듈(common/) 경로: 소스 실행 시 ../common, exe는 spec에서 함께 묶음
_HERE = Path(__file__).resolve().parent
for _p in (_HERE.parent / "common", _HERE / "common", _HERE.parent / "BU_LotID", _HERE):
    if _p.exists() and str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import eeprom  # noqa: E402
import history_db  # noqa: E402
import oneclick_inputs as inputs  # noqa: E402
import oneclick_models as models  # noqa: E402
import ui_style as ui  # noqa: E402
from batch import BatchDialog  # noqa: E402
from eeprom_dialog import EepromDialog  # noqa: E402
from oneclick_help import HELP  # noqa: E402
from oneclick_images import with_images  # noqa: E402
from oneclick_inputs import find_pair, sniff_kind  # noqa: E402,F401  (시험에서 oc.find_pair로 사용)
from oneclick_process import VERSION, clean_df, detect_ld, process, read_df  # noqa: E402,F401

APP_TITLE = f"NEOVUE_OneClick_정리_{VERSION}"

TEMPLATE_NAME = "양식_Daily data_BU설비_광학데이터_날짜.xlsx"   # v1.6: exe에 같이 묶고, exe 옆에 두면 그 파일을 우선
DEFAULT_TEMPLATE_PATH = ("C:/Users/TOVIS/Desktop/업무/00. 곽원용/01. PJT/2025/3. 12.9 inch_VDA129BLAC01/"
                         "0. 양산 대응 폴더/Daily data 정리/" + TEMPLATE_NAME)   # v1.7.0: 항상 이 양식 ('변경'으로 고른 때만 예외)
SETTINGS_NAME = "OneClick_settings.json"
DB_DEFAULT_NAME = "BU_History_DB.xlsx"

def app_base_dir() -> Path:
    return Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else _HERE


# ---------------------------------------------------------------- 화면 (v1.6: 노트북 화면 대응 · 경로 기억 · 진행률)
T = ui.T

BATCH_TEXT = "여러 날짜 연속 정리 (폴더에서 날짜 선택)"


class OneClickApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_TITLE} {ui.AUTHOR}")
        ui.fit_window(root, 900, 900, 720, 560)
        ui.apply_icon(root)
        self.style, self.font = ui.setup_style(root)

        self.last_saved_file = None
        self.last_saved_folder = None
        self._main_thread = threading.current_thread()
        self._auto_inputs = frozenset()      # v1.7.0: 툴이 자동으로 채운 칸
        self._ld_auto, self._ld_path = False, None
        self._batch_running, self._batch_stop = False, False
        ui.release_caret(root)
        self.settings_path = app_base_dir() / SETTINGS_NAME
        self.settings = self._load_settings()
        self.template_path = self.find_template()
        self.status = tk.StringVar(value="대기 중")

        self.setup_ui()
        self.log("프로그램이 시작되었습니다.")
        for line in self._db_msg.splitlines():
            self.log(line)
        self._save_settings()
        self.check_template()

    # ---- 설정 저장 (각자 PC) — v1.6: 마지막 폴더·양식·저장 폴더도 기억
    def _load_settings(self):
        s = {"db_path": "", "db_merged": [], "make_cpk": True, "append_db": True,
             "make_individual": True, "make_images": True, "last_input_dir": "", "save_dir": "", "template_custom": ""}
        try:
            s.update(json.loads(self.settings_path.read_text(encoding="utf-8")))
        except (OSError, ValueError):
            pass
        # v1.5.1: 누적 DB 기본 위치 = 문서\BU_Tools (트렌드 리포트와 같은 파일). exe 옆 옛 DB는 처음 한 번 합침
        self._db_msg = ""
        try:
            s["db_path"], self._db_msg = history_db.adopt_shared_db(
                s.get("db_path"), app_base_dir() / DB_DEFAULT_NAME, s.setdefault("db_merged", []))
        except Exception as exc:
            s["db_path"] = s.get("db_path") or str(history_db.default_db_path())
            self._db_msg = f"⚠ 이전 DB를 합치지 못했습니다: {exc}"
        return s

    def _save_settings(self):
        self.settings.update({"db_path": self.ent_db.get().strip(), "make_cpk": self.var_cpk.get(),
                              "append_db": self.var_db.get(), "make_individual": self.var_make_individual.get(),
                              "make_images": self.var_images.get(), "save_dir": self.ent_save.get().strip()})
        self.settings.pop("template_path", None)      # v1.6이 남긴 exe 임시 폴더 경로는 쓰지 않음
        try:
            self.settings_path.write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding="utf-8")
        except OSError:
            pass

    def _path_row(self, parent, row, label, button_text, command):
        ttk.Label(parent, text=label, style="Cap.TLabel").grid(row=row, column=0, sticky="w", pady=4)
        ent = ttk.Entry(parent)
        ent.grid(row=row, column=1, sticky="ew", padx=(10, 6), pady=4)
        ttk.Button(parent, text=button_text, command=command, width=7).grid(row=row, column=2, pady=4)
        ui.show_tail(ent)
        return ent

    def setup_ui(self):
        hdr = ui.header(self.root, APP_TITLE, self.font)
        ui.help_button(hdr, lambda: ui.show_help(self.root, APP_TITLE, HELP, app_base_dir()))
        ttk.Label(hdr, textvariable=self.status, style="HeadStatus.TLabel").pack(side="right", padx=(0, 6))

        scroll = ui.ScrollFrame(self.root)                 # v1.6: 화면이 작으면 스크롤
        scroll.pack(fill="both", expand=True)
        body = ttk.Frame(scroll.body, padding=(14, 8))
        body.pack(fill="both", expand=True)

        # ① 입력 파일
        c1, _ = ui.card(body, "① 입력 파일", "색좌표(CA410·LV)를 고르면 같은 폴더의 LMK6를 자동으로 찾아 채움")
        g = ttk.Frame(c1, style="Card.TFrame")
        g.pack(fill="x", pady=(8, 0))
        self.ent_ca = self._path_row(g, 0, "색좌표 (CA410/LV)", "찾기", lambda: self.browse_file(self.ent_ca, "CA410"))
        self.ent_lmk = self._path_row(g, 1, "LMK6 (BU/WU)", "찾기", lambda: self.browse_file(self.ent_lmk, "LMK6"))
        self.ent_lmk.bind("<FocusOut>", lambda _e: self.update_ld_detection())
        self.ent_temp = self._path_row(g, 2, "양식 파일", "변경", self.browse_template)
        self.ent_temp.insert(0, self.template_path or "")
        self.ent_save = self._path_row(g, 3, "저장 폴더", "찾기", self.browse_folder)
        self.ent_save.insert(0, self.settings.get("save_dir", ""))
        g.columnconfigure(1, weight=1)
        self.lbl_kind = tk.Label(c1, text="", fg=T["warn_fg"], bg=T["warn"], anchor="w", padx=8, pady=3,
                                 font=(self.font, 9, "bold"))
        self.var_make_individual = tk.BooleanVar(value=bool(self.settings.get("make_individual", True)))
        self.chk_individual = ttk.Checkbutton(c1, text="개별 정리 파일(Cleaned) 생성 (2개 시트 구성)",
                                              variable=self.var_make_individual)
        self.chk_individual.pack(anchor="w", pady=(8, 0))
        self.var_images = tk.BooleanVar(value=bool(self.settings.get("make_images", True)))
        ttk.Checkbutton(c1, text="BU Image도 함께 정리  —  LMK6와 같은 폴더의 BU Image (없으면 건너뜀)",
                        variable=self.var_images).pack(anchor="w", pady=(4, 0))

        # ② 분석 옵션
        c2, _ = ui.card(body, "② 분석 옵션")
        opt = ttk.Frame(c2, style="Card.TFrame")
        opt.pack(fill="x", pady=(8, 0))
        self.var_cpk = tk.BooleanVar(value=bool(self.settings.get("make_cpk", True)))
        ttk.Checkbutton(opt, text="공정능력(Cp/Cpk) 시트 생성  —  WU 80~100 · BU 50~100",
                        variable=self.var_cpk).grid(row=0, column=0, columnspan=3, sticky="w", pady=2)
        self.var_ld = tk.BooleanVar(value=False)
        ttk.Checkbutton(opt, text="LD 모델 (BU 미측정)  —  BU Cp/Cpk 제외, 'N/A (LD 모델)' 표기", variable=self.var_ld,
                        command=self._hide_ld_note).grid(row=1, column=0, columnspan=3, sticky="w", pady=2)
        self.lbl_ld = tk.Label(opt, text="", fg=T["warn_fg"], bg=T["warn"], anchor="w", padx=8, pady=3,
                               font=(self.font, 9, "bold"))
        self.var_db = tk.BooleanVar(value=bool(self.settings.get("append_db", True)))
        ttk.Checkbutton(opt, text="누적 DB에 적재 (트렌드 리포트용, 측정 시각 함께 저장)",
                        variable=self.var_db).grid(row=3, column=0, columnspan=3, sticky="w", pady=2)
        ttk.Label(opt, text="DB 위치", style="Cap.TLabel").grid(row=4, column=0, sticky="w", pady=(4, 0))
        self.ent_db = ttk.Entry(opt)
        self.ent_db.insert(0, self.settings.get("db_path", ""))
        ui.show_tail(self.ent_db)
        self.ent_db.grid(row=4, column=1, sticky="ew", padx=(10, 6), pady=(4, 0))
        ttk.Button(opt, text="변경", command=self.browse_db, width=7).grid(row=4, column=2, pady=(4, 0))
        ttk.Label(opt, text="EEPROM 번지", style="Cap.TLabel").grid(row=5, column=0, sticky="w", pady=(6, 0))
        self.var_eeprom = tk.StringVar()
        ttk.Label(opt, textvariable=self.var_eeprom, style="Note.TLabel").grid(
            row=5, column=1, sticky="w", padx=(10, 6), pady=(6, 0))
        ttk.Button(opt, text="설정", command=lambda: self.edit_eeprom_table(eeprom.file_info(self.ent_ca.get().strip())),
                   width=7).grid(row=5, column=2, pady=(6, 0))
        self._show_eeprom()
        opt.columnconfigure(1, weight=1)

        # 실행 버튼 (v1.6: 진행률이 버튼에 채워짐)
        self.btn_run = ui.ProgressButton(body, self.start_process, self.font, idle="▶  One-Click 정리 시작",
                                         running="정리 중", done="✓  정리 완료", bg=T["app"])
        self.btn_run.pack(fill="x", pady=(0, 6))
        self.btn_batch = ttk.Button(body, text=BATCH_TEXT, command=self.start_batch)
        self.btn_batch.pack(fill="x", pady=(0, 10))

        # ③ 결과 · 처리 로그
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

    # ---- LD 자동 감지 (D3 B안: 데이터 검사로 미리 체크, 사람은 확인)
    def update_ld_detection(self):
        path = self.ent_lmk.get().strip()
        if path == self._ld_path:                # 같은 파일이면 다시 검사하지 않음 (직접 바꾼 체크 유지)
            return
        self._ld_path = path
        if detect_ld(path):
            self._ld_auto = True
            self.var_ld.set(True)
            self.lbl_ld.config(text="ⓘ BU 값이 전부 같은 값입니다 (σ = 0) → LD 모델로 자동 선택했습니다. 아니면 체크를 해제하세요.")
            self.lbl_ld.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(2, 4))
            self.log("데이터 검사: BU 값이 모두 같음 → LD 모델로 자동 선택")
        else:
            if self._ld_auto:                    # v1.7.0: 이전 날짜의 LD 자동 체크가 남지 않게
                self.var_ld.set(False)
                self.log("데이터 검사: BU 값이 서로 다름 → LD 모델 자동 선택 해제")
            self._ld_auto = False
            self._hide_ld_note()

    def _hide_ld_note(self):
        self.lbl_ld.grid_remove()

    def log(self, msg):
        line = f"[{datetime.now().strftime('%H:%M:%S')}] {msg}\n"
        if threading.current_thread() is self._main_thread:
            self._append_log(line)
        else:
            self.root.after(0, self._append_log, line)

    def _append_log(self, line):
        self.txt_log.config(state="normal")
        self.txt_log.insert(tk.END, line)
        self.txt_log.see(tk.END)
        self.txt_log.config(state="disabled")

    def _set_result_buttons(self, enabled: bool):
        state = "normal" if enabled else "disabled"
        self.btn_open_f.config(state=state)
        self.btn_open_d.config(state=state)

    # ---- 양식 파일 (v1.7.0: '변경'으로 직접 고른 양식 → 정해진 경로 → exe 옆 → exe에 들어 있는 기본 양식)
    def find_template(self):
        base = app_base_dir()
        cands = [self.settings.get("template_custom") or "", DEFAULT_TEMPLATE_PATH, str(base / TEMPLATE_NAME)]
        if getattr(sys, "frozen", False):
            cands.append(str(Path(getattr(sys, "_MEIPASS", "")) / TEMPLATE_NAME))
        for c in cands:
            if c and os.path.exists(c):
                return c
        return ""

    def check_template(self):
        path = self.ent_temp.get()
        if path and os.path.exists(path):
            inside = getattr(sys, "frozen", False) and str(Path(getattr(sys, "_MEIPASS", ""))) in path
            self.log(f"양식 파일: {path}" + (" (⚠ 정해진 경로에 양식이 없어 exe에 들어 있는 기본 양식 사용)" if inside else ""))
        else:
            self.log("⚠ 양식 파일을 찾지 못했습니다. '변경'으로 양식 엑셀을 골라 주세요 (한 번 고르면 기억).")

    def _initial_dir(self):
        d = self.settings.get("last_input_dir") or ""
        return d if d and os.path.isdir(d) else None

    def _show_kind(self, text):
        if text:
            self.lbl_kind.config(text=text)
            self.lbl_kind.pack(fill="x", pady=(6, 0), before=self.chk_individual)
        else:
            self.lbl_kind.pack_forget()

    def browse_file(self, entry, name):
        p = filedialog.askopenfilename(title=f"{name} 파일 선택", initialdir=self._initial_dir(),
                                       filetypes=[("Data files", "*.csv *.xlsx *.xls")])
        if not p:
            return
        self.settings["last_input_dir"] = os.path.dirname(p)
        # v1.7.0: 다른 날짜를 고르면 짝 파일·저장 폴더도 따라가고 로그에 남김
        state = {"CA410": self.ent_ca.get().strip(), "LMK6": self.ent_lmk.get().strip(),
                 "save_dir": self.ent_save.get().strip(), "auto": self._auto_inputs}
        new, lines = inputs.select_input(state, name, p)
        self._auto_inputs = new["auto"]
        for ent, key in ((self.ent_ca, "CA410"), (self.ent_lmk, "LMK6"), (self.ent_save, "save_dir")):
            if ent.get().strip() != new[key]:
                self._set(ent, new[key])
        for line in lines:
            self.log(line)
        # v1.6: 칸을 바꿔 넣었는지 바로 확인
        kind = sniff_kind(p)
        notes = [line for line in lines if line.startswith("⚠")]
        if kind and kind != name:
            lbl = inputs.LABELS
            notes.append(f"ⓘ 고른 파일은 {lbl[kind]} 파일로 보입니다 ({lbl[name]} 칸). 칸이 바뀌지 않았는지 확인하세요.")
        self._show_kind(" ".join(notes))
        self._save_settings()
        self.update_ld_detection()

    @staticmethod
    def _set(entry, value):
        ui.set_entry(entry, value)

    def browse_template(self):
        cur = self.ent_temp.get().strip()
        p = filedialog.askopenfilename(title="양식 파일 선택", initialdir=os.path.dirname(cur) if cur else None,
                                       filetypes=[("Excel files", "*.xlsx")])
        if p:
            self._set(self.ent_temp, p)
            self.settings["template_custom"] = p
            self._save_settings()
            self.log(f"양식 파일 변경: {os.path.basename(p)} (다음 실행에도 기억)")

    def browse_folder(self):
        p = filedialog.askdirectory(title="저장 폴더 선택", initialdir=self.ent_save.get().strip() or None)
        if p:
            self._set(self.ent_save, p)
            self._save_settings()
            self.log(f"저장 폴더를 직접 설정했습니다: {p}")

    def browse_db(self):
        p = filedialog.asksaveasfilename(title="누적 DB 파일 위치", defaultextension=".xlsx",
                                         initialfile=DB_DEFAULT_NAME, filetypes=[("Excel files", "*.xlsx")])
        if p:
            self._set(self.ent_db, p)
            self._save_settings()

    # ---- 여러 날짜 연속 정리 (v1.7.0)
    def start_batch(self):
        if self._batch_running:
            self._batch_stop = True
            self.btn_batch.config(text="지금 날짜까지만 정리하고 중지합니다…", state="disabled")
            return
        if self.btn_run.state_ != "idle":
            return
        if not os.path.exists(self.ent_temp.get().strip()):
            messagebox.showwarning("알림", "양식 파일을 찾을 수 없습니다.\n→ '변경'으로 양식 엑셀을 골라 주세요.")
            return
        last = self._initial_dir()
        dlg = BatchDialog(self.root, os.path.dirname(last) if last else "", inputs.scan_days)
        self.root.wait_window(dlg)
        if not dlg.result:
            return
        table = self._eeprom_table(*[d["CA410"] for d in dlg.result])
        if table is None:
            return
        ok, db_model = self._db_model(self.ent_temp.get().strip(), [(d["name"], (d["CA410"], d["LMK6"])) for d in dlg.result])
        if not ok:
            return
        self._save_settings()
        opts = {"eeprom_table": table, "db_model": db_model, "template_path": self.ent_temp.get().strip(), "make_individual": self.var_make_individual.get(),
                "make_images": self.var_images.get(), "make_cpk": self.var_cpk.get(), "append_db": self.var_db.get(), "db_path": self.ent_db.get().strip()}
        self._batch_running, self._batch_stop = True, False
        self.btn_batch.config(text="연속 정리 중지 (지금 날짜까지만)")
        self.btn_run.start()
        self.status.set(f"연속 정리 0/{len(dlg.result)}")
        self.log(f"여러 날짜 연속 정리 시작: {len(dlg.result)}일")
        threading.Thread(target=self._run_batch, args=(dlg.result, opts), daemon=True).start()

    def _run_batch(self, days, opts):
        results = []
        try:
            results = inputs.run_batch(
                days, opts, with_images(process), detect_ld, self.log, stop=lambda: self._batch_stop,
                on_day=lambda i, n, r: self.root.after(0, self._day_done, i, n, r),
                progress=lambda p, t: self.root.after(0, self.btn_run.progress, p, t))
        except Exception as exc:
            self.log(f"❌ 연속 정리 에러: {exc}")
        self.root.after(0, self._batch_done, results, len(days))

    def _day_done(self, i, n, r):
        db = f" · DB {r['db'][0]:,}행 추가, {r['db'][1]:,}행 중복" if r["db"] else ""
        self.log(f"🔔 [{i}/{n}] {r['name']} " + (f"정리 완료{db}" if r["ok"] else f"확인 필요: {r['error']}"))
        self.status.set(f"연속 정리 {i}/{n} · {r['name']} {'완료' if r['ok'] else '확인 필요'}")
        self.root.bell()
        if r["out"]:
            self.last_saved_file, self.last_saved_folder = r["out"], os.path.dirname(r["out"])
            self.result_var.set(f"결과 파일: {r['name']} / {os.path.basename(r['out'])}")
            self._set_result_buttons(True)

    def _batch_done(self, results, total):
        self._batch_running = False
        self.btn_batch.config(text=BATCH_TEXT, state="normal")
        bad = [r for r in results if not r["ok"]]
        good = len(results) - len(bad)
        self._finish(good == total, f"연속 정리 {good}/{total} 완료")
        self.log(f"여러 날짜 연속 정리 끝: 완료 {good}일 · 확인 필요 {len(bad)}일 · 실행 안 함 {total - len(results)}일")
        if bad:
            messagebox.showwarning("연속 정리", "확인이 필요한 날짜가 있습니다.\n\n"
                                   + "\n".join(f"• {r['name']}: {r['error']}" for r in bad))

    # ---- EEPROM 번지표 (v1.7.2: 툴 안에서 편집)
    def _load_eeprom(self):
        """번지표를 읽음. 잘못된 파일이면 안내하고 None"""
        try:
            return eeprom.load_table(app_base_dir() / eeprom.TABLE_NAME)
        except (OSError, ValueError) as exc:
            self.log(f"❌ {exc}")
            messagebox.showerror("EEPROM 번지표", str(exc))
            return None

    def _show_eeprom(self):
        try:
            table = eeprom.load_table(app_base_dir() / eeprom.TABLE_NAME)
            text = " · ".join(f"{code} → {item['address']}" for code, item in sorted(table.items())[:3])
            self.var_eeprom.set((text or "등록된 모델 없음") + (f" 외 {len(table) - 3}개" if len(table) > 3 else ""))
        except (OSError, ValueError):
            self.var_eeprom.set("⚠ 번지표 파일을 읽지 못했습니다")

    def _eeprom_table(self, *ca_paths):
        """실행에 쓸 번지표. 번지표에 없는 모델이 있으면 지금 입력할지 물어봄"""
        table = self._load_eeprom()
        if table is None:
            return None
        infos = [eeprom.file_info(p) for p in ca_paths if p]
        info = {k: sorted({v for i in infos for v in i[k]}) for k in ("codes", "addresses")}
        missing = eeprom.missing_models(info, table)
        if missing and messagebox.askyesno(
                "EEPROM 번지", f"번지표에 없는 모델입니다: {', '.join(missing)}\n\n지금 번지를 입력할까요?\n"
                "(아니오: EEPROM 값을 비워 두고 진행)") and self.edit_eeprom_table(info):
            return self._load_eeprom()
        return table

    # ---- 다른 모델 확인 (v1.7.6)
    def _db_model(self, template, days) -> tuple[bool, str]:
        """days = [(날짜 이름, 파일 경로들)]. → (계속할지, 누적 DB에 남길 모델 코드 · 빈 글자 = 모두 넣음)"""
        if not self.var_db.get():
            return True, ""
        code = models.template_code(template)
        found = [(name, models.find_other(paths, code)) for name, paths in days]
        found = [(name, other) for name, other in found if other]
        if not found:
            return True, ""
        code = code or models.base_code(models.all_lots(p for _, paths in days for p in paths), "")
        shown = [f"• {name + ': ' if name else ''}{models.summary(other)}" for name, other in found]
        more = [f"… 외 {len(shown) - 10}일"] if len(shown) > 10 else []
        answer = messagebox.askyesnocancel(
            "다른 모델 확인", f"기준 모델({code})과 다른 LotID가 있습니다.\n\n" + "\n".join(shown[:10] + more)
            + "\n\n누적 DB에서 제외할까요?\n(예: 제외하고 진행 · 아니요: 모두 넣고 진행 · 취소: 실행 안 함)\n"
            "※ Daily data 엑셀과 공정능력에는 그대로 들어갑니다.", icon="warning")
        result = {True: "누적 DB에서 제외", False: "모두 누적 DB에 넣음", None: "실행 취소"}[answer]
        self.log(f"⚠ 다른 모델 LotID {sum(sum(o.values()) for _, o in found):,}개 → {result}")
        return answer is not None, code if answer else ""

    def edit_eeprom_table(self, info) -> bool:
        if self._load_eeprom() is None:
            return False
        dlg = EepromDialog(self.root, app_base_dir() / eeprom.TABLE_NAME, info)
        self.root.wait_window(dlg)
        if dlg.saved:
            self._show_eeprom()
            self.log(f"EEPROM 번지표를 저장했습니다: {self.var_eeprom.get()}")
        return dlg.saved

    def start_process(self):
        # v1.5: 입력 검사를 화면 스레드에서 먼저 (v1.4.1의 '처리 중...' 버튼 고착 수정)
        ca_path, lmk_path = self.ent_ca.get().strip(), self.ent_lmk.get().strip()
        if not any([ca_path, lmk_path]):
            messagebox.showwarning("알림", "정리할 파일을 하나 이상 선택해 주세요.")
            return
        for label, path in (("CA410", ca_path), ("LMK6", lmk_path)):
            if path and not os.path.exists(path):
                messagebox.showwarning("알림", f"{label} 파일을 찾을 수 없습니다.\n{path}\n\n→ '찾기'로 다시 골라 주세요.")
                return
        save_dir = self.ent_save.get().strip()
        if not save_dir:
            messagebox.showwarning("알림", "저장 폴더를 지정해 주세요.")
            return
        if not os.path.isdir(save_dir):
            messagebox.showwarning("알림", f"저장 폴더가 없습니다.\n{save_dir}\n\n→ '찾기'로 다시 골라 주세요.")
            return
        if ca_path and lmk_path and not os.path.exists(self.ent_temp.get().strip()):
            messagebox.showwarning("알림", "양식 파일을 찾을 수 없습니다.\n→ '변경'으로 양식 엑셀을 골라 주세요.")
            return
        if self.var_cpk.get() and lmk_path and not self.var_ld.get() and detect_ld(lmk_path):
            if messagebox.askyesno("LD 모델 확인", "BU 값이 모두 같습니다 (σ = 0).\nLD 모델(BU 미측정)로 보입니다.\n\nBU Cp/Cpk를 계산에서 제외할까요?"):
                self.var_ld.set(True)
        table = self._eeprom_table(ca_path)
        if table is None:
            return
        ok, db_model = self._db_model(self.ent_temp.get().strip(), [("", (ca_path, lmk_path))])
        if not ok:
            return
        self._save_settings()
        opts = {"eeprom_table": table, "db_model": db_model, "ca_path": ca_path, "lmk_path": lmk_path, "template_path": self.ent_temp.get().strip(),
                "save_dir": save_dir, "make_individual": self.var_make_individual.get(),
                "make_images": self.var_images.get(), "make_cpk": self.var_cpk.get(), "ld": self.var_ld.get(),
                "append_db": self.var_db.get(), "db_path": self.ent_db.get().strip()}
        self.btn_run.start()
        self.status.set("처리 중")
        threading.Thread(target=self.run, args=(opts,), daemon=True).start()

    def run(self, opts):
        try:
            result = with_images(process)(opts, self.log, progress=lambda p, t: self.root.after(0, self.btn_run.progress, p, t))
            out_path = result.get("out_path")
            if out_path:
                self.last_saved_file = out_path
                self.last_saved_folder = opts["save_dir"]
                self.root.after(0, self._done, out_path, result)
            else:
                self.log("⚠ 작업은 완료되었으나 생성된 파일이 없습니다 (옵션 확인).")
                self.root.after(0, self._finish, False, "완료 (생성 파일 없음)")
        except Exception as e:
            self.log(f"❌ 에러: {e}")
            self.root.after(0, self._finish, False, "오류")
            self.root.after(0, messagebox.showerror, "오류", ui.friendly_error(e))

    def _finish(self, ok, status):
        self.btn_run.finish(ok)
        self.status.set(status)

    def _done(self, out_path, result):
        db_error, image_error, image_out = result.get("db_error"), result.get("image_error"), result.get("image_out")
        # v1.6: 완료 팝업 대신 버튼 '✓ 정리 완료' + 결과 파일 이름 표시 (DB 적재 실패만 알림)
        self._set_result_buttons(True)
        names = [os.path.basename(p) for p in (out_path, image_out) if p]
        self.result_var.set(f"결과 파일: {' · '.join(names)}")
        self._finish(not image_error, "확인 필요" if image_error else "완료")
        if image_error:
            messagebox.showwarning("BU Image", "데이터 정리는 끝났지만 BU Image는 정리하지 못했습니다.\n\n" + image_error)
        if db_error:
            messagebox.showwarning("누적 DB", "정리 파일은 만들었지만 누적 DB에는 넣지 못했습니다.\n\n" + db_error
                                   + "\n\n→ DB 파일을 엑셀에서 닫고 같은 파일로 다시 실행하면 DB에만 추가됩니다 (중복은 자동 제외).")

    def open_last_file(self):
        if self.last_saved_file:
            self._open(self.last_saved_file)

    def open_last_folder(self):
        if self.last_saved_folder:
            self._open(self.last_saved_folder)

    def _open(self, path):
        try:
            ui.open_path(path)
        except OSError as exc:
            messagebox.showerror("열기 실패", ui.friendly_error(exc))


if __name__ == "__main__":
    root = tk.Tk()
    app = OneClickApp(root)
    root.mainloop()
