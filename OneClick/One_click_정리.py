import json
import os
import subprocess
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

import pandas as pd
from openpyxl import load_workbook

# 공용 모듈(common/) 경로: 소스 실행 시 ../common, exe는 spec에서 함께 묶음
_HERE = Path(__file__).resolve().parent
for _p in (_HERE.parent / "common", _HERE / "common", _HERE):
    if _p.exists() and str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import capability_sheet  # noqa: E402
import eeprom  # noqa: E402
import history_db  # noqa: E402
import oneclick_inputs as inputs  # noqa: E402
import ui_style as ui  # noqa: E402
from capability import is_constant, summary_line  # noqa: E402
from oneclick_batch import BatchDialog  # noqa: E402
from oneclick_inputs import find_pair, sniff_kind  # noqa: E402,F401  (시험에서 oc.find_pair로 사용)

VERSION = "v1.7.1"
APP_TITLE = f"NEOVUE_OneClick_정리_{VERSION}"

# [설정] 시간 포맷 및 기본 양식 경로
TIME_FMT = "%Y.%m.%d %H:%M:%S"
TEMPLATE_NAME = "양식_Daily data_BU설비_광학데이터_날짜.xlsx"   # v1.6: exe에 같이 묶고, exe 옆에 두면 그 파일을 우선
DEFAULT_TEMPLATE_PATH = ("C:/Users/TOVIS/Desktop/업무/00. 곽원용/01. PJT/2025/3. 12.9 inch_VDA129BLAC01/"
                         "0. 양산 대응 폴더/Daily data 정리/" + TEMPLATE_NAME)   # v1.7.0: 항상 이 양식 ('변경'으로 고른 때만 예외)
SUPPORTED_TIME_FORMATS = (
    "%Y.%m.%d %H:%M:%S",
    "%Y-%m-%d %H:%M:%S",
    "%Y/%m/%d %H:%M:%S",
)
SETTINGS_NAME = "OneClick_settings.json"
DB_DEFAULT_NAME = "BU_History_DB.xlsx"

# 시트별 선별 컬럼 정의
CA_SELECTED_COLS = [
    "Time", "Panel", "Panel_ID",
    "Red_X", "Red_Y",
    "Green_X", "Green_Y",
    "Blue_X", "Blue_Y",
    "White_SX", "White_SY", "White_LV",
    "Black_LV", eeprom.ADDR, eeprom.VALUE
]

LMK_SELECTED_COLS = [
    "Time", "Panel", "Panel_ID", "Judge",
    "Black_Uniformity", "White_Uniformity"
]

TEMPLATE_START_ROW = 20
TEMPLATE_MAPPING = {
    'Red_X': 6, 'Red_Y': 7, 'Green_X': 8, 'Green_Y': 9, 'Blue_X': 10, 'Blue_Y': 11,
    'White_SX': 13, 'White_SY': 14, 'White_LV': 15, 'Black_LV': 16,
    'White_Uniformity': 19, 'Black_Uniformity': 20, eeprom.VALUE: 27
}


def app_base_dir() -> Path:
    return Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else _HERE


# ---------------------------------------------------------------- 데이터 처리 (화면과 분리)
# v1.6.1: EEPROM 값은 16진수 글자('06', '1B')라 숫자로 읽으면 앞 0이 사라짐 → 글자로 읽음
_TEXT_COLS = {f"EEPROM_{i}": str for i in range(256)} | {"EEPROM_Verify": str}


def _strip_text(df):
    for c in df.columns:
        if c in _TEXT_COLS:
            df[c] = df[c].astype("string").str.strip().astype(object).where(df[c].notna(), None)
    return df


def read_df(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == '.csv':
        last_error = None
        for encoding in ("utf-8-sig", "utf-8", "cp949", "euc-kr"):
            try:
                return _strip_text(pd.read_csv(path, encoding=encoding, dtype=_TEXT_COLS))
            except UnicodeDecodeError as exc:
                last_error = exc
        raise last_error
    return _strip_text(pd.read_excel(path, dtype=_TEXT_COLS))


def clean_df(df):
    df = df.copy()
    # 시간 처리
    if "Time" in df.columns:
        df["Time_dt"] = pd.to_datetime(df["Time"], format=TIME_FMT, errors="coerce")
        for fmt in SUPPORTED_TIME_FORMATS[1:]:
            missing = df["Time_dt"].isna()
            if not missing.any():
                break
            parsed = pd.to_datetime(df.loc[missing, "Time"], format=fmt, errors="coerce")
            df.loc[missing, "Time_dt"] = parsed
        df = df[df["Time_dt"].notna()]
        df = df.sort_values("Time_dt")

    # Panel_ID 기준 최신화
    if "Panel_ID" in df.columns:
        df["Panel_ID"] = df["Panel_ID"].astype(str).str.strip().str.replace(" ", "", regex=False).str.replace("-", "", regex=False).str.replace("_", "", regex=False)
        df["Panel_ID"] = df["Panel_ID"].str.replace(".0", "", regex=False).str.upper()
        df = df.drop_duplicates(subset=["Panel_ID"], keep="last")
        df = df.sort_values("Panel_ID")

    return df


def detect_ld(lmk_path) -> bool:
    """LMK6 DataLog의 BU(Black_Uniformity)가 전부 같은 값이면 LD 모델로 판단 (D3 B안)."""
    if not lmk_path or not os.path.exists(lmk_path):
        return False
    try:
        df = read_df(lmk_path)
    except Exception:
        return False
    return "Black_Uniformity" in df.columns and is_constant(df["Black_Uniformity"])


def save_individual_file(df, mode, save_dir):
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    out_path = os.path.join(save_dir, f"{mode}_cleaned_{timestamp}.xlsx")
    selected_cols = CA_SELECTED_COLS if mode == "CA410" else LMK_SELECTED_COLS
    actual_cols = [c for c in selected_cols if c in df.columns]   # 실제 데이터에 있는 컬럼만 (에러 방지)
    df_selected = df[actual_cols].copy()
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Sheet1_All", index=False)
        df_selected.to_excel(writer, sheet_name="Sheet2_Selected", index=False)
    return out_path


def _template_meta(ws):
    cut = ws["R2"].value if ws["R2"].value else ""
    code = ws["R3"].value if ws["R3"].value else ""
    return str(cut).strip(), str(code).strip()


def _fix_model_code(ws, code, panel_ids, log) -> str:
    """v1.7.1: 결과 파일의 모델 코드(R3)를 LotID의 실제 모델 코드로 (양식 원본은 그대로). 모델명(R2)은 바꾸지 않음"""
    found = sorted(set(panel_ids.map(history_db.model_code)) - {""})
    if len(found) > 1:
        log(f"   ⚠ LotID에 모델 코드가 여러 개입니다: {', '.join(found)} → 양식의 {code} 유지")
    if len(found) != 1 or found[0] == code:
        return code
    ws["R3"] = found[0]
    log(f"   모델 코드: {code} → {found[0]} (LotID 기준)")
    return found[0]


def _cap_frame(df):
    """공정능력 계산용 표: LotID, WU, BU, time(LMK 측정 시각 우선)"""
    t = df["LMK_Time"] if "LMK_Time" in df else df.get("Time_dt")
    if "Time_dt" in df and t is not None:
        t = t.fillna(df["Time_dt"])
    return pd.DataFrame({"LotID": df["Panel_ID"].values,
                         "WU": pd.to_numeric(df.get("White_Uniformity"), errors="coerce").values,
                         "BU": pd.to_numeric(df.get("Black_Uniformity"), errors="coerce").values,
                         "time": pd.to_datetime(t).values})


def _db_rows(df, cut_model, ld, ca_path, lmk_path):
    t = df["LMK_Time"] if "LMK_Time" in df else df.get("Time_dt")
    if "Time_dt" in df and t is not None:
        t = t.fillna(df["Time_dt"])
    num = lambda c: pd.to_numeric(df[c], errors="coerce") if c in df else None
    rows = pd.DataFrame({
        "LotID": df["Panel_ID"].values,
        "모델명": cut_model,
        "측정일시": pd.to_datetime(t).values,
        "채널": df["Panel"].values if "Panel" in df else None,
        "Red_X": num("Red_X"), "Red_Y": num("Red_Y"), "Green_X": num("Green_X"), "Green_Y": num("Green_Y"),
        "Blue_X": num("Blue_X"), "Blue_Y": num("Blue_Y"),
        "White_x": num("White_SX"), "White_y": num("White_SY"),
        "White_LV": num("White_LV"), "Black_LV": num("Black_LV"),
        "WU": num("White_Uniformity"), "BU": num("Black_Uniformity"),
        "판정": df["Judge"].values if "Judge" in df else None,
        "EEPROM_값": [None if pd.isna(v) else str(v) for v in df[eeprom.VALUE]] if eeprom.VALUE in df else None,
        "EEPROM_번지": df[eeprom.ADDR].values if eeprom.ADDR in df else None,
    })
    rows["CR"] = pd.to_numeric(rows["White_LV"], errors="coerce") / pd.to_numeric(rows["Black_LV"], errors="coerce")
    rows["모델코드"] = rows["LotID"].map(history_db.model_code)
    rows["생산일"] = rows["LotID"].map(history_db.prod_date)
    rows["LD"] = "Y" if ld else ""
    rows["출처"] = f"Tool A {VERSION}"
    rows["원본파일"] = " / ".join(os.path.basename(p) for p in (ca_path, lmk_path) if p)
    rows["Tool"] = f"OneClick {VERSION}"
    return rows


def process(opts: dict, log=print, progress=None) -> dict:
    """opts: ca_path, lmk_path, template_path, save_dir, make_individual, make_cpk, ld, append_db, db_path, eeprom_table
    progress(퍼센트, 단계 글자) — 화면 진행 표시용 (v1.6)"""
    def step(pct, text):
        if progress:
            progress(pct, text)
    ca_path, lmk_path = opts.get("ca_path") or "", opts.get("lmk_path") or ""
    save_dir, temp_path = opts["save_dir"], opts.get("template_path") or ""
    ld = bool(opts.get("ld"))
    result = {"out_path": None, "caps": None, "db": None}
    df_ca = df_lmk = None
    if ca_path:
        step(5, "색좌표 정리")
        log("색좌표(CA410/LV) 데이터 정리 중...")
        raw = read_df(ca_path)
        df_ca = clean_df(raw)
        log(f"   색좌표 {len(raw)}건 → {len(df_ca)}건 (중복 {len(raw) - len(df_ca)}건 제거)")
        df_ca, lines = eeprom.apply(df_ca, opts.get("eeprom_table") or eeprom.DEFAULT_TABLE)   # v1.7.1: 모델별 번지 · Hex
        for line in lines:
            log("   " + line)
        if eeprom.VALUE in df_ca:
            log("   " + inputs.hex_summary(df_ca, eeprom.VALUE))
    if lmk_path:
        step(18, "LMK6 정리")
        log("LMK6 데이터 정리 중...")
        raw = read_df(lmk_path)
        df_lmk = clean_df(raw)
        log(f"   LMK6 {len(raw)}건 → {len(df_lmk)}건 (중복 {len(raw) - len(df_lmk)}건 제거)")

    lmk_file = None
    if opts.get("make_individual"):
        step(30, "개별 정리 파일")
        if df_ca is not None:
            log("CA410 개별 정리 파일(2개 시트) 생성 중...")
            res = save_individual_file(df_ca, "CA410", save_dir)
            if not (ca_path and lmk_path):
                result["out_path"] = res
        if df_lmk is not None:
            log("LMK6 개별 정리 파일(2개 시트) 생성 중...")
            lmk_file = save_individual_file(df_lmk, "LMK6", save_dir)
            if not (ca_path and lmk_path):
                result["out_path"] = lmk_file

    merged, wb, cut_model, code = None, None, "", ""
    if ca_path and lmk_path:
        if not os.path.exists(temp_path):
            raise FileNotFoundError(f"양식 파일을 찾을 수 없습니다: {temp_path}")
        if "Panel_ID" not in df_ca.columns or "Panel_ID" not in df_lmk.columns:
            raise ValueError("CA410/LMK6 양쪽 모두 Panel_ID 컬럼이 필요합니다.")
        step(45, "병합 · 양식 기입")
        log("데이터 병합 중...")
        lmk_subset = df_lmk[[c for c in ["Panel_ID", "Black_Uniformity", "White_Uniformity", "Judge", "Time_dt"]
                             if c in df_lmk.columns]].rename(columns={"Time_dt": "LMK_Time"})
        merged = pd.merge(df_ca, lmk_subset, on="Panel_ID", how="outer").sort_values("Panel_ID")
        log("양식 기입 중...")
        wb = load_workbook(temp_path)
        ws = wb.active
        cut_model, code = _template_meta(ws)
        code = _fix_model_code(ws, code, merged["Panel_ID"], log)
        for i, row in enumerate(merged.itertuples(), start=TEMPLATE_START_ROW):
            ws.cell(row=i, column=2, value=i - TEMPLATE_START_ROW + 1)
            ws.cell(row=i, column=3, value=row.Panel_ID)
            for attr, col in TEMPLATE_MAPPING.items():
                if hasattr(row, attr):
                    value = getattr(row, attr)
                    if attr != eeprom.VALUE:
                        ws.cell(row=i, column=col, value=value)
                        continue
                    cell = ws.cell(row=i, column=col, value=None if pd.isna(value) else value)
                    cell.number_format = "@"           # v1.7.0: 엑셀에서 다시 편집해도 Hex 글자 유지

    # ---- v1.5: 공정능력 시트 (BU/WU, LMK6 데이터가 있을 때)
    base_df = merged if merged is not None else df_lmk
    if opts.get("make_cpk") and base_df is not None and "White_Uniformity" in base_df.columns:
        step(60, "공정능력(Cp/Cpk) 계산")
        log(f"공정능력 계산 중... (LotID별 최신 1건, n = {len(base_df)}){' · LD 모델: BU 제외' if ld else ''}")
        model = " ".join(x for x in (cut_model, code) if x) or history_db.model_code(base_df["Panel_ID"].iloc[0])
        meta = {"model": model, "version": f"Tool A {VERSION}",
                "source": " / ".join(os.path.basename(p) for p in (ca_path, lmk_path) if p)}
        target_wb = wb
        if target_wb is None:
            if lmk_file:
                target_wb = load_workbook(lmk_file)
            else:
                from openpyxl import Workbook
                target_wb = Workbook()
                target_wb.remove(target_wb.active)
        caps = capability_sheet.write_sheet(target_wb, _cap_frame(base_df), ld, meta)
        result["caps"] = caps
        for c in caps.values():
            log("   " + summary_line(c))
            for w in c.warnings:
                if not c.ld:
                    log(f"   ⚠ {c.name}: {w}")
        if wb is None:
            if lmk_file:
                target_wb.save(lmk_file)
            else:
                result["out_path"] = os.path.join(save_dir, f"공정능력_BU_WU_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
                target_wb.save(result["out_path"])

    if wb is not None:
        step(82, "엑셀 저장")
        out_path = os.path.join(save_dir, f"Daily data 통합정리_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        wb.save(out_path)
        result["out_path"] = out_path
        log(f"✅ 통합 완료: {os.path.basename(out_path)}")
        if opts.get("make_cpk") and result["caps"]:
            log(f"   └ 시트 추가: {capability_sheet.SHEET_NAME}")

    # ---- v1.5: 누적 DB 적재 (트렌드 리포트용, 측정 시각 포함)
    if opts.get("append_db") and base_df is not None:
        step(92, "누적 DB 적재")
        try:
            rows = _db_rows(base_df, cut_model, ld, ca_path, lmk_path)
            st = history_db.append_rows(opts["db_path"], rows)
            added, skipped = st["added"], st["skipped"]
            result["db"] = (added, skipped)
            log(f"누적 DB 적재: {added}행 추가" + (f", 이미 있는 {skipped}행 건너뜀" if skipped else "")
                + f" · DB 전체 {st['total']}행")
        except history_db.DBLockedError as exc:
            log(f"⚠ 누적 DB 적재 실패: {exc}")
            result["db_error"] = str(exc)
    step(100, "완료")
    return result


# ---------------------------------------------------------------- 화면 (v1.6: 노트북 화면 대응 · 경로 기억 · 진행률)
T = ui.T
HELP = [
    ("이 툴이 하는 일", ["색좌표(4호기 CA410DataLog · 3호기 LVDataLog)·LMK6(BU/WU) DataLog를 정리해 Daily data 양식에 채우고,",
                     "공정능력(Cp/Cpk) 시트와 트렌드 리포트용 누적 DB까지 한 번에 만듭니다."]),
    ("순서", ["① 색좌표 칸 '찾기'로 파일 선택 → 같은 폴더에 짝이 되는 LMK6 파일이 있으면 자동으로 채워짐",
            "② 저장 폴더 확인 (처음 한 번 고르면 다음부터 기억)",
            "③ 파란 'One-Click 정리 시작' → 버튼이 채워지며 진행률 표시 → '결과 파일 열기'",
            "다른 날짜 파일을 고르면 짝 파일과 저장 폴더도 그 날짜로 바뀜 (처리 로그에 표시)"]),
    ("EEPROM 번지", ["'번지표' 버튼 → 모델 코드마다 번지(address)를 적어 저장. 다음 실행부터 바로 적용",
                  "format: auto(자동 판단) · hex(이미 Hex) · dec(10진수를 Hex로 변환). 판단할 수 없으면 값을 바꾸지 않고 알림",
                  "번지표에 없는 모델은 추측하지 않고 비워 두며 로그로 알림"]),
    ("여러 날짜", ["'여러 날짜 연속 정리' → 월 폴더 선택 → 날짜 체크 → 시작. 결과는 각 날짜 폴더에 저장",
               "한 날짜가 끝날 때마다 로그·알림음으로 알리고, 실패한 날짜는 건너뛰어 마지막에 모아서 보여 줌"]),
    ("칸 설명", ["양식 파일: 정해진 경로의 양식을 쓰고, 그 파일이 없는 PC에서는 exe 옆 → exe에 들어 있는 양식 순으로 씀",
              "LD 모델: BU 값이 전부 같으면 자동 체크 (BU Cp/Cpk 제외)",
              "누적 DB: 문서\\BU_Tools\\BU_History_DB.xlsx — 트렌드 리포트가 같은 파일을 씀"]),
    ("자주 나는 문제", ["'파일이 열려 있어 저장할 수 없습니다' → 결과 엑셀이나 누적 DB를 엑셀에서 닫고 다시 실행",
                   "'LMK6 파일로 보입니다' 안내 → CA410·LMK6 칸이 바뀌지 않았는지 확인",
                   "WU -100(측정 이상값) 행은 Cp/Cpk에서 자동 제외되고 시트 4행에 표시"]),
]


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
             "make_individual": True, "last_input_dir": "", "save_dir": "", "template_custom": ""}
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
                              "save_dir": self.ent_save.get().strip()})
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
        self.ent_db.grid(row=4, column=1, sticky="ew", padx=(10, 6), pady=(4, 0))
        ttk.Button(opt, text="변경", command=self.browse_db, width=7).grid(row=4, column=2, pady=(4, 0))
        ttk.Label(opt, text="EEPROM 번지", style="Cap.TLabel").grid(row=5, column=0, sticky="w", pady=(6, 0))
        ttk.Label(opt, text="LotID의 모델 코드로 번지를 찾아 Hex로 정리 (10진수면 변환)", style="Note.TLabel").grid(
            row=5, column=1, sticky="w", padx=(10, 6), pady=(6, 0))
        ttk.Button(opt, text="번지표", command=self.open_eeprom_table, width=7).grid(row=5, column=2, pady=(6, 0))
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
        entry.delete(0, tk.END)
        entry.insert(0, value)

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
        dlg = BatchDialog(self.root, os.path.dirname(last) if last else "", self.font)
        self.root.wait_window(dlg)
        if not dlg.result:
            return
        table = self._eeprom_table()
        if table is None:
            return
        self._save_settings()
        opts = {"eeprom_table": table, "template_path": self.ent_temp.get().strip(), "make_individual": self.var_make_individual.get(),
                "make_cpk": self.var_cpk.get(), "append_db": self.var_db.get(), "db_path": self.ent_db.get().strip()}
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
                days, opts, process, detect_ld, self.log, stop=lambda: self._batch_stop,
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

    # ---- EEPROM 번지표 (v1.7.1)
    def _eeprom_table(self):
        """실행할 때마다 다시 읽어 수정한 내용이 바로 반영됨. 잘못된 파일이면 안내하고 None"""
        try:
            return eeprom.load_table(app_base_dir() / eeprom.TABLE_NAME)
        except (OSError, ValueError) as exc:
            self.log(f"❌ {exc}")
            messagebox.showerror("EEPROM 번지표", str(exc))
            return None

    def open_eeprom_table(self):
        path = app_base_dir() / eeprom.TABLE_NAME
        if not path.exists() and self._eeprom_table() is None:
            return
        try:
            if os.name == "nt":
                subprocess.Popen(["notepad.exe", str(path)])
            else:
                ui.open_path(path)
        except OSError as exc:
            messagebox.showerror("열기 실패", ui.friendly_error(exc))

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
        table = self._eeprom_table()
        if table is None:
            return
        self._save_settings()
        opts = {"eeprom_table": table, "ca_path": ca_path, "lmk_path": lmk_path, "template_path": self.ent_temp.get().strip(),
                "save_dir": save_dir, "make_individual": self.var_make_individual.get(),
                "make_cpk": self.var_cpk.get(), "ld": self.var_ld.get(),
                "append_db": self.var_db.get(), "db_path": self.ent_db.get().strip()}
        self.btn_run.start()
        self.status.set("처리 중")
        threading.Thread(target=self.run, args=(opts,), daemon=True).start()

    def run(self, opts):
        try:
            result = process(opts, self.log, progress=lambda p, t: self.root.after(0, self.btn_run.progress, p, t))
            out_path = result.get("out_path")
            if out_path:
                self.last_saved_file = out_path
                self.last_saved_folder = opts["save_dir"]
                self.root.after(0, self._done, out_path, result.get("db_error"))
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

    def _done(self, out_path, db_error=None):
        # v1.6: 완료 팝업 대신 버튼 '✓ 정리 완료' + 결과 파일 이름 표시 (DB 적재 실패만 알림)
        self._set_result_buttons(True)
        self.result_var.set(f"결과 파일: {os.path.basename(out_path)}")
        self._finish(True, "완료")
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
