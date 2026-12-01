"""Tool A 데이터 처리 (화면 없음): DataLog 읽기 · 정리 · 양식 기입 · 공정능력 시트 · 누적 DB 적재"""
from __future__ import annotations

import os
from datetime import datetime

import pandas as pd
from openpyxl import load_workbook

import capability_sheet
import eeprom
import history_db
import oneclick_inputs as inputs
import oneclick_models as models
from capability import is_constant, summary_line

VERSION = "v1.7.6"

# [설정] 시간 포맷 및 기본 양식 경로
TIME_FMT = "%Y.%m.%d %H:%M:%S"
SUPPORTED_TIME_FORMATS = (
    "%Y.%m.%d %H:%M:%S",
    "%Y-%m-%d %H:%M:%S",
    "%Y/%m/%d %H:%M:%S",
)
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
    """opts: ca_path, lmk_path, template_path, save_dir, make_individual, make_cpk, ld, append_db, db_path, eeprom_table,
    db_model(있으면 이 모델과 다른 LotID는 누적 DB에 넣지 않음)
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
            dropped = {}
            if opts.get("db_model"):
                rows, dropped = models.keep_same(rows, opts["db_model"])
            if dropped:
                log(f"⚠ 다른 모델은 누적 DB에서 제외: {models.summary(dropped)}")
            if dropped and rows.empty:
                result["db"] = (0, 0)
                log("누적 DB 적재: 넣을 행이 없습니다.")
                step(100, "완료")
                return result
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
