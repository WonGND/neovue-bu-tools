"""BU 트렌드 리포트 — 과거 파일 읽기 + 리포트 생성 (화면과 분리).

그래프는 `CHARTS` 모듈을 통해서만 그린다. 엑셀 기본 차트(B안)로 바꿀 때는
같은 함수 이름을 가진 모듈로 CHARTS만 교체하면 된다.
"""
from __future__ import annotations

import io
import os
import re
import sys
from datetime import date, datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

_HERE = Path(__file__).resolve().parent
for _p in (_HERE.parent / "common", _HERE / "common"):
    if _p.exists() and str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import charts as CHARTS  # noqa: E402
import history_db as db  # noqa: E402
from capability import SPECS, capability, grade, is_constant, is_invalid_wu  # noqa: E402

VERSION = "v0.8.2"
FONT = "맑은 고딕"
DEFAULT_SETTINGS = {
    "bu_sigma_increase_pct": 20.0,      # 직전 이벤트 대비 BU σ 증가 경고(%)
    "wu_mean_shift": 1.0,               # 평균 이동 경고(%p)
    "bu_mean_shift": 3.0,
    "ng_rate_increase": 2.0,            # NG율 증가 경고(%p)
    "daily_mean_dev_sigma": 0.5,        # 이벤트 안 일자 평균이 이벤트 평균에서 몇 σ 벗어나면 표시
    "white_typ": {"WINE": [0.293, 0.320], "VDA129BLAC01": [0.293, 0.320], "VMA129BLAC01": [0.293, 0.320]},
    "gcs": 0.005,
}
TEMPLATE_COLS = {"LotID": 3, "Red_X": 6, "Red_Y": 7, "Green_X": 8, "Green_Y": 9, "Blue_X": 10, "Blue_Y": 11,
                 "White_x": 13, "White_y": 14, "White_LV": 15, "Black_LV": 16, "WU": 19, "BU": 20, "EEPROM_값": 27}
_thin = Side(style="thin", color="CBD5E1")
_BOX = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
_HEAD = PatternFill("solid", fgColor="1E3A5F")


# ------------------------------------------------------------------ 과거 Daily data 파일 읽기
def date_from_filename(path) -> date | None:
    m = re.search(r"(20\d{6})[_-]?\d{0,6}", Path(path).stem)
    if m:
        try:
            return datetime.strptime(m.group(1), "%Y%m%d").date()
        except ValueError:
            return None
    return None


class NotDailyFile(ValueError):
    """Tool A 'Daily data 통합정리' 양식이 아닌 파일"""


def is_daily_sheet(ws) -> bool:
    """양식 표시: B19 'CPK' 머리글 + P2·P3 모델 칸 ('• Cut. Model :', '• Model :')"""
    def txt(cell):
        v = ws[cell].value
        return "" if v is None else str(v).strip()
    return txt("B19").upper() == "CPK" and "MODEL" in txt("P2").upper() and "MODEL" in txt("P3").upper()


def parse_daily_file(path) -> dict:
    """Tool A 'Daily data 통합정리' 결과 파일 → {'rows': DataFrame, 'model': .., 'code': .., 'date': ..}"""
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    if not is_daily_sheet(ws):                 # CA410/LMK6 cleaned 등 다른 엑셀은 읽지 않음
        wb.close()
        raise NotDailyFile(Path(path).name)
    cut = ws["R2"].value or ""
    code = ws["R3"].value or ""
    recs = []
    for row in ws.iter_rows(min_row=20, max_col=27, values_only=True):
        lot = row[2]
        if lot is None or str(lot).strip() == "":
            if recs:
                break
            continue
        recs.append({k: row[c - 1] for k, c in TEMPLATE_COLS.items()})
    wb.close()
    df = pd.DataFrame(recs, columns=list(TEMPLATE_COLS))
    for c in df.columns:
        if c not in ("LotID", "EEPROM_값"):
            df[c] = pd.to_numeric(df[c], errors="coerce")
    df["CR"] = df["White_LV"] / df["Black_LV"]
    d = date_from_filename(path) or datetime.fromtimestamp(os.path.getmtime(path)).date()
    return {"rows": df, "model": str(cut).strip(), "code": str(code).strip(), "date": d,
            "ld": bool(len(df) > 1 and is_constant(df["BU"]))}


def rows_for_db(parsed: dict, meas_date: date, path, manual_event: str = "") -> pd.DataFrame:
    df = parsed["rows"].copy()
    df["모델명"] = parsed["model"]
    df["모델코드"] = df["LotID"].map(db.model_code).replace("", parsed["code"])
    df["측정일시"] = pd.Timestamp(meas_date)
    df["생산일"] = df["LotID"].map(db.prod_date)
    df["판정"] = np.where((df["WU"] < SPECS["WU"][0]) | ((df["BU"] < SPECS["BU"][0]) & (not parsed["ld"])), "NG", "OK")
    df["LD"] = "Y" if parsed["ld"] else ""
    df["이벤트(수동)"] = manual_event or ""
    df["출처"] = db.UPLOAD_SOURCE
    df["원본파일"] = Path(path).name
    df["Tool"] = f"BU_TREND {VERSION}"
    df["EEPROM_값"] = df["EEPROM_값"].map(lambda v: None if pd.isna(v) else str(v)).astype(object)   # 빈 값이 'None' 글자가 되지 않게
    return df


# ------------------------------------------------------------------ 엑셀 도우미
def _title(ws, cell, text, sub=None):
    ws[cell] = text
    ws[cell].font = Font(name=FONT, size=16, bold=True, color="1E3A5F")
    if sub:
        c = ws[cell]
        ws.cell(c.row + 1, c.column, sub).font = Font(name=FONT, size=9, color="6B7280")


def _table(ws, r0, c0, header, rows, fills=None, widths=None):
    for j, h in enumerate(header):
        c = ws.cell(r0, c0 + j, h)
        c.font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
        c.fill = _HEAD
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _BOX
    ws.row_dimensions[r0].height = 30
    for i, row in enumerate(rows, start=1):
        for j, v in enumerate(row):
            c = ws.cell(r0 + i, c0 + j, v)
            c.font = Font(name=FONT, size=9, bold=(j == 0))
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = _BOX
            if fills and (i - 1, j) in fills:
                c.fill = PatternFill("solid", fgColor=fills[(i - 1, j)])
    return r0 + len(rows) + 1


_EMU = 9525


def _col_px(ws, idx: int) -> int:
    w = ws.column_dimensions[get_column_letter(idx)].width
    return int((w if w else 8.43) * 7 + 5)


def _row_px(ws, idx: int) -> int:
    h = ws.row_dimensions[idx].height
    return int((h if h else 15) * 96 / 72)


def _img(ws, png: bytes, anchor: str, width_px: int, two_cell: bool = False) -> int:
    """그림 넣기. 반환 = 차지하는 행 수. two_cell=True면 '셀에 맞춰 이동·크기 조절'
    (행을 접으면 그림도 같이 숨음 — 측정일별 시트의 이벤트 접기용)"""
    img = XLImage(io.BytesIO(png))
    ratio = width_px / img.width
    img.width, img.height = width_px, int(img.height * ratio)
    n_rows = int(img.height * 0.75 / 15) + 1
    if not two_cell:
        ws.add_image(img, anchor)
        return n_rows
    letter, row = coordinate_from_string(anchor)
    c0, r0 = column_index_from_string(letter), row
    c, left = c0, img.width
    while left > _col_px(ws, c):
        left -= _col_px(ws, c)
        c += 1
    r, top = r0, img.height
    while top > _row_px(ws, r):
        top -= _row_px(ws, r)
        r += 1
    img.anchor = TwoCellAnchor(editAs="twoCell", _from=AnchorMarker(col=c0 - 1, colOff=0, row=r0 - 1, rowOff=0),
                               to=AnchorMarker(col=c - 1, colOff=left * _EMU, row=r - 1, rowOff=top * _EMU))
    ws.add_image(img)
    return r - r0 + 1


def _r(v, nd=2):
    return round(float(v), nd) if v is not None and np.isfinite(v) else "N/A"


# ------------------------------------------------------------------ v0.8 배치 도우미 (노트북 1366 화면 폭 기준)
SCREEN_PX = 1260            # 엑셀 창(노트북, 100%)에서 가로 스크롤 없이 보이는 폭 — 그림·표를 이 안에 둠
PAIR_W = 600                # 나란히 놓는 그래프 한 장 폭
GAP_PX = 12
GRID_W = 9                  # 거시·미시 시트 열 너비(글자) — 고정해야 그림 위치가 엑셀에서 계산과 같음


def _grid(ws, n_cols: int = 40) -> None:
    ws.column_dimensions["A"].width = 2
    for k in range(2, n_cols + 1):
        ws.column_dimensions[get_column_letter(k)].width = GRID_W


def _col_at(ws, px: int) -> str:
    """시트 왼쪽 끝에서 px 이상 떨어진 첫 열 (그림 두 장을 나란히 둘 때 오른쪽 그림 자리)"""
    x, c = 0, 1
    while x < px:
        x += _col_px(ws, c)
        c += 1
    return get_column_letter(c)


def _hex(color: str) -> str:
    return color.lstrip("#").upper()


def _ev_mark(cell, color: str):
    """이벤트 이름 칸 왼쪽에 이벤트 색 막대 (그래프와 같은 색)"""
    b = cell.border
    cell.border = Border(left=Side(style="thick", color=_hex(color)), right=b.right, top=b.top, bottom=b.bottom)


def _section(ws, row: int, text: str, sub: str | None = None) -> int:
    """구역 제목 (번호 + 이름) — 다음 내용이 시작할 행을 돌려줌"""
    c = ws.cell(row, 2, text)
    c.font = Font(name=FONT, size=12, bold=True, color="1E3A5F")
    for cc in range(2, 2 + 18):
        ws.cell(row, cc).border = Border(bottom=Side(style="medium", color="1E3A5F"))
    if sub:
        ws.cell(row + 1, 2, sub).font = Font(name=FONT, size=9, color="6B7280")
        return row + 3
    return row + 2                                   # 제목과 그래프 사이 한 줄 여백


def _event_legend(ws, row: int, labels, colors) -> None:
    ws.cell(row, 2, "이벤트 색").font = Font(name=FONT, size=9, bold=True, color="6B7280")
    for i, (lab, col) in enumerate(zip(labels, colors)):
        c = ws.cell(row, 3 + i * 2, f"■ {lab}")
        c.font = Font(name=FONT, size=10, bold=True, color=_hex(col))


def _grade_legend(ws, row: int, col: int) -> None:
    """칸 색 = Cp·Cpk 등급 (표 아래 범례)"""
    ws.cell(row, col, "칸 색 = Cp·Cpk 등급").font = Font(name=FONT, size=9, bold=True, color="6B7280")
    for i, (txt, fill) in enumerate((("양호 ≥1.67", "D1FAE5"), ("적합 ≥1.33", "DBEAFE"),
                                     ("주의 ≥1.00", "FEF3C7"), ("부적합 <1.00", "FEE2E2"))):
        c = ws.cell(row, col + 2 + i * 2, txt)
        c.fill = PatternFill("solid", fgColor=fill)
        c.font = Font(name=FONT, size=9, color="374151")
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=row, start_column=col + 2 + i * 2, end_row=row, end_column=col + 3 + i * 2)


# ------------------------------------------------------------------ 리포트
def _event_stats(name, g, ev_row):
    g = g.sort_values("측정일시")
    ld = (g["LD"].astype(str) == "Y").any() or (len(g) > 1 and is_constant(g["BU"]))
    cw = capability(g["WU"], "WU")
    cb = capability(g["BU"], "BU", ld=ld)
    ng = ((g["WU"] < SPECS["WU"][0]) | ((g["BU"] < SPECS["BU"][0]) & (not ld))).mean() * 100
    d = pd.to_datetime(g["측정일"], errors="coerce").dropna()
    period = ""
    if len(d):
        a, b = d.min().date(), d.max().date()
        period = str(a) if a == b else f"{a} ~ {b}"
    return {"name": name, "g": g, "ld": ld, "cw": cw, "cb": cb, "ng": ng, "period": period,
            "model": ", ".join(sorted(set(g["모델명"].dropna().astype(str)) - {""})) or (ev_row["모델"] if ev_row is not None else ""),
            "memo": ev_row["메모"] if ev_row is not None else "",
            "lv": g["White_LV"].mean(), "lv_sd": g["White_LV"].std(), "cr": g["CR"].mean(), "cr_sd": g["CR"].std(),
            "wx": g["White_x"].mean(), "wy": g["White_y"].mean()}


# ------------------------------------------------------------------ 변화 감지 (v0.3: 설명 보강, 별도 시트)
CHANGE_MEANING = {
    "BU σ": "BU 산포(흩어짐) 증가",
    "BU 평균": "BU 분포 전체가 이동",
    "BU Cpk 등급": "BU 공정능력 등급 하락 (규격 하한 50 대비 여유 감소)",
    "WU 평균": "WU 분포 전체가 이동",
    "WU Cpk 등급": "WU 공정능력 등급 하락 (규격 하한 80 대비 여유 감소)",
    "NG율": "규격 미달(WU<80 또는 BU<50) 비율 증가",
    "전체": "모델이 달라 비교하지 않음 (같은 모델끼리만 비교)",
}


def _criteria(st) -> dict:
    return {"BU σ": f"+{st['bu_sigma_increase_pct']:.0f}% 이상 증가",
            "BU 평균": f"±{st['bu_mean_shift']:g} 이상 이동",
            "BU Cpk 등급": "한 단계 이상 하락",
            "WU 평균": f"±{st['wu_mean_shift']:g} 이상 이동",
            "WU Cpk 등급": "한 단계 이상 하락",
            "NG율": f"+{st['ng_rate_increase']:g}%p 이상 증가",
            "전체": "—"}


def _typ(model, st):
    """모델 이름에 맞는 White Typ (설정 white_typ). 없으면 None (GCS 원 생략)"""
    model = str(model or "")
    typ = None
    for key, v in st["white_typ"].items():
        if key and key.upper() in model.upper():
            typ = tuple(v)
    return typ


def _change_detection(stats, st):
    """직전 이벤트(시간순 바로 앞)와 비교. 반환: (행 목록, 확인 필요 건수)
    행: [이벤트, 비교 대상, 항목, 변화, 변화량, 경고 기준, 결과, 의미]"""
    crit = _criteria(st)
    flags, n_hit = [], 0
    order = ["부적합", "주의", "적합", "양호"]
    for prev, cur in zip(stats, stats[1:]):
        if str(prev["model"]).strip().upper() != str(cur["model"]).strip().upper():
            flags.append([cur["name"], prev["name"], "전체", f"{prev['model']} → {cur['model']}", "", crit["전체"],
                          "비교 생략", CHANGE_MEANING["전체"]])
            continue
        checks = []
        if not (prev["ld"] or cur["ld"]):
            d_sig = (cur["cb"].sigma_overall / prev["cb"].sigma_overall - 1) * 100
            checks.append(("BU σ", f"{prev['cb'].sigma_overall:.2f} → {cur['cb'].sigma_overall:.2f}", f"{d_sig:+.0f}%",
                           d_sig >= st["bu_sigma_increase_pct"]))
            dm = cur["cb"].mean - prev["cb"].mean
            checks.append(("BU 평균", f"{prev['cb'].mean:.2f} → {cur['cb'].mean:.2f}", f"{dm:+.2f}",
                           abs(dm) >= st["bu_mean_shift"]))
            g0, g1 = grade(prev["cb"].cpk)[0], grade(cur["cb"].cpk)[0]
            checks.append(("BU Cpk 등급", f"{g0} → {g1}", f"{cur['cb'].cpk - prev['cb'].cpk:+.2f}",
                           order.index(g1) < order.index(g0)))
        dm = cur["cw"].mean - prev["cw"].mean
        checks.append(("WU 평균", f"{prev['cw'].mean:.2f} → {cur['cw'].mean:.2f}", f"{dm:+.2f}",
                       abs(dm) >= st["wu_mean_shift"]))
        g0, g1 = grade(prev["cw"].cpk)[0], grade(cur["cw"].cpk)[0]
        checks.append(("WU Cpk 등급", f"{g0} → {g1}", f"{cur['cw'].cpk - prev['cw'].cpk:+.2f}",
                       order.index(g1) < order.index(g0)))
        dng = cur["ng"] - prev["ng"]
        checks.append(("NG율", f"{prev['ng']:.1f}% → {cur['ng']:.1f}%", f"{dng:+.1f}%p", dng >= st["ng_rate_increase"]))
        for item, chg, amt, hit in checks:
            n_hit += bool(hit)
            flags.append([cur["name"], prev["name"], item, chg, amt, crit[item], "⚠ 확인 필요" if hit else "정상",
                          CHANGE_MEANING[item] if hit else ""])
    return flags, n_hit


def _change_sheet(wb, flags, st, invalid_msg=""):
    ws = wb.create_sheet("변화 감지", 1)
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFGHIJ", (2, 13, 13, 13, 19, 10, 17, 13, 44, 2)):
        ws.column_dimensions[col].width = w
    _title(ws, "B2", "변화 감지 — 직전 이벤트 대비", "이벤트 요약 시트의 이벤트를 시간 순으로 놓고, 각 이벤트를 바로 앞 이벤트와 비교")
    guide = [("읽는 법", True),
             ("① 비교 방법  각 이벤트를 시간 순으로 바로 앞 이벤트와 비교합니다 (같은 모델끼리만, 모델이 다르면 비교 생략).", False),
             ("② 결과  '⚠ 확인 필요' = 경고 기준을 넘은 변화 · '정상' = 기준 이내.  "
              "※ 불량 판정이 아니라 '달라졌다'는 신호입니다.", False),
             ("③ 내용  ⚠ 행에만 표시 — 어떤 변화인지.", False),
             ("④ Cpk 등급  양호 ≥ 1.67 · 적합 ≥ 1.33 · 주의 ≥ 1.00 · 부적합 < 1.00 (Cp·Cpk 같은 기준).  "
              "규격: WU 80~100 · BU 50~100", False)]
    fill = PatternFill("solid", fgColor="EFF6FF")
    for i, (txt, bold) in enumerate(guide):
        r = 4 + i
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
        c = ws.cell(r, 2, txt)
        c.font = Font(name=FONT, size=10 if not bold else 11, bold=bold, color="1E3A5F" if bold else "374151")
        c.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
        for cc in range(2, 10):
            ws.cell(r, cc).fill = fill
        ws.row_dimensions[r].height = 20
    r = 10
    if invalid_msg:                                  # v0.5: WU -100 제외 알람
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
        c = ws.cell(r, 2, invalid_msg)
        c.font = Font(name=FONT, size=10, bold=True, color="991B1B")
        c.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
        for cc in range(2, 10):
            ws.cell(r, cc).fill = PatternFill("solid", fgColor="FEE2E2")
        ws.row_dimensions[r].height = 22
        r += 2
    if flags:
        ff = {}
        for i, f in enumerate(flags):
            if f[6].startswith("⚠"):
                ff[(i, 6)] = "FEE2E2"
                ff[(i, 7)] = "FEF2F2"
            elif f[6] == "비교 생략":
                ff[(i, 6)] = "E5E7EB"
        end = _table(ws, r, 2, ["이벤트", "비교 대상\n(직전 이벤트)", "항목", "변화 (직전 → 이번)", "변화량", "경고 기준",
                               "결과", "내용"], flags, ff)
        for rr in range(r + 1, end):
            ws.cell(rr, 9).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.auto_filter.ref = f"B{r}:I{end - 1}"
        ws.freeze_panes = f"B{r + 1}"
        r = end + 1
    else:
        ws.cell(r, 2, "비교할 이벤트가 2개 이상일 때 표시됩니다.").font = Font(name=FONT, size=9, color="6B7280")


def generate(db_path, selected_events: list[str], out_path, metrics=("BU·WU", "White 휘도·CR", "White x/y"),
             settings: dict | None = None, log=print, progress=None) -> str:
    """progress(퍼센트 0~100, 단계 글자) — 화면의 진행 표시용 (v0.6)"""
    def step(pct, text):
        if progress:
            progress(pct, text)
    st = {**DEFAULT_SETTINGS, **(settings or {})}
    step(2, "누적 DB 읽는 중")
    data, events = db.load(db_path)
    if data.empty:
        raise ValueError("누적 DB에 데이터가 없습니다.")
    data, events, _ = db.migrate_period_events(data, events)      # v0.1 기간 이벤트도 같은 방식으로
    data = db.assign_events(data, events)
    first = (data[data["이벤트"] != ""].assign(_d=pd.to_datetime(data["측정일"], errors="coerce"))
             .groupby("이벤트")["_d"].min().sort_values())
    ev_order = [str(e) for e in first.index]
    selected = [e for e in ev_order if e in selected_events] + [e for e in selected_events if e not in ev_order]
    data = data[data["이벤트"].isin(selected)].copy()
    if data.empty:
        raise ValueError("선택한 이벤트에 해당하는 데이터가 없습니다. 날짜를 이벤트로 묶었는지 확인하세요.")
    for c in ("WU", "BU", "White_LV", "Black_LV", "CR", "White_x", "White_y"):
        data[c] = pd.to_numeric(data[c], errors="coerce")
    # v0.5: WU -100 = 측정 이상값 → 분석(Cp/Cpk·그림·변화 감지·NG)에서 제외, 요약·변화 감지에 알람, Raw에는 표시
    bad = is_invalid_wu(data["WU"])
    invalid = data[bad].sort_values("측정일시").drop_duplicates(subset=["이벤트", "LotID"], keep="last")
    data = data[~bad]
    # 같은 이벤트 안 동일 LotID는 최신 측정 1건
    data = data.sort_values("측정일시").drop_duplicates(subset=["이벤트", "LotID"], keep="last")
    n_invalid = invalid.groupby("이벤트").size().to_dict()
    invalid_msg = ""
    if len(invalid):
        parts = ", ".join(f"{e} {n_invalid[e]}건" for e in selected if e in n_invalid)
        invalid_msg = (f"⚠ WU -100(측정 이상값) {len(invalid)}건 제외 — {parts} · "
                       "Cp/Cpk·그림·변화 감지·NG 이력에 넣지 않음 (Raw 시트 '분석 제외' 열에 표시)")
        log(invalid_msg)
    ev_rows = {str(r["이벤트명"]): r for _, r in events.iterrows()}
    stats = [_event_stats(e, data[data["이벤트"] == e], ev_rows.get(e)) for e in selected if (data["이벤트"] == e).any()]
    labels = [s["name"] for s in stats]
    for s_ in stats:
        s_["n_invalid"] = int(n_invalid.get(s_["name"], 0))
    log(f"리포트 대상: {', '.join(labels)} (총 {len(data)}행)")

    step(12, "이벤트 요약 · 변화 감지")
    ev_colors = dict(zip(labels, CHARTS.event_colors(len(labels))))     # v0.8: 이벤트 색 — 모든 그래프·표 같은 색
    wb = Workbook()
    # ---- 1. 이벤트 요약 (v0.8: 노트북 한 화면 폭 안에 — 위: 변화 감지 한 줄 · 한눈 보드 + Cpk 추이, 아래: 표 · 메모)
    ws = wb.active
    ws.title = "이벤트 요약"
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFGHIJKLMNOPQRS", (2, 12, 21, 9, 7) + (8,) * 12 + (18, 2)):
        ws.column_dimensions[col].width = w
    _title(ws, "B2", "트렌드 리포트 — 이벤트 요약",
           f"BU_TREND {VERSION} · {datetime.now():%Y-%m-%d %H:%M} · 대상: {', '.join(labels)} · 이벤트 안 동일 LotID는 최신 1건")
    flags, n_hit = _change_detection(stats, st)
    warn = [None] + [sum(1 for f in flags if f[0] == s["name"] and f[6].startswith("⚠")) for s in stats[1:]]
    # 변화 감지 결과를 맨 위 한 줄로 (눌러서 '변화 감지' 시트로)
    if flags:
        msg = (f"⚠ 변화 감지: 직전 이벤트 대비 확인 필요 {n_hit}건 → '변화 감지' 시트" if n_hit
               else "✓ 변화 감지: 직전 이벤트 대비 모든 항목이 기준 이내 → '변화 감지' 시트")
    else:
        msg = "변화 감지: 비교할 이벤트가 2개 이상일 때 '변화 감지' 시트에 표시됩니다."
    c = ws.cell(4, 2, msg)
    c.font = Font(name=FONT, size=11, bold=True, color="B91C1C" if n_hit else ("15803D" if flags else "6B7280"),
                  underline="single" if flags else None)
    c.hyperlink = "#'변화 감지'!A1"
    top = 5
    if invalid_msg:
        c = ws.cell(5, 2, invalid_msg)
        c.font = Font(name=FONT, size=10, bold=True, color="B91C1C")
        top = 6
    top += 1
    board_rows = [{"name": s["name"], "period": s["period"], "n": len(s["g"]), "wu_cpk": s["cw"].cpk,
                   "bu_cpk": None if s["ld"] else s["cb"].cpk, "ng": s["ng"], "warn": w, "color": ev_colors[s["name"]]}
                  for s, w in zip(stats, warn)]
    board_w = 690
    h1 = _img(ws, CHARTS.summary_board(board_rows), f"B{top}", board_w)
    left = _col_px(ws, 1) + board_w + GAP_PX
    right_col = _col_at(ws, left)
    used = sum(_col_px(ws, k) for k in range(1, column_index_from_string(right_col)))
    total = sum(_col_px(ws, k) for k in range(1, 19))
    h2 = _img(ws, CHARTS.cpk_ng_combo(labels, [s["cw"].cpk for s in stats],
                                      [None if s["ld"] else s["cb"].cpk for s in stats], [s["ng"] for s in stats],
                                      warn, "Cpk 추이 + NG율 (WU<80 또는 BU<50)"), f"{right_col}{top}",
              max(420, min(560, total - used)))
    top = top + max(h1, h2) + 1
    hdr = ["이벤트", "기간", "모델", "n", "WU 평균", "WU Cp", "WU Cpk", "BU 평균", "BU σ", "BU Cp", "BU Cpk",
           "W 휘도 평균", "CR 평균", "W x", "W y", "NG율", "메모"]
    rows, fills = [], {}
    for i, s in enumerate(stats):
        cw, cb = s["cw"], s["cb"]
        rows.append([s["name"], s["period"], s["model"], len(s["g"]), _r(cw.mean), _r(cw.cp), _r(cw.cpk),
                     "N/A" if s["ld"] else _r(cb.mean), "N/A" if s["ld"] else _r(cb.sigma_overall),
                     "N/A (LD)" if s["ld"] else _r(cb.cp), "N/A (LD)" if s["ld"] else _r(cb.cpk),
                     _r(s["lv"], 1), _r(s["cr"], 0), _r(s["wx"], 4), _r(s["wy"], 4), f"{s['ng']:.1f}%", s["memo"]])
        for j, v in ((5, cw.cp), (6, cw.cpk)) + (() if s["ld"] else ((9, cb.cp), (10, cb.cpk))):
            fills[(i, j)] = grade(v)[1]
    ws.cell(top, 2, "이벤트 요약").font = Font(name=FONT, size=12, bold=True, color="1E3A5F")
    r = _table(ws, top + 1, 2, hdr, rows, fills)
    ws.auto_filter.ref = f"B{top + 1}:R{r - 1}"
    for i, s_ in enumerate(stats):
        _ev_mark(ws.cell(top + 2 + i, 2), ev_colors[s_["name"]])
        if s_["n_invalid"]:                            # 해당 이벤트의 n 칸에 표시
            cell = ws.cell(top + 2 + i, 5)
            cell.value = f"{len(s_['g'])} (−{s_['n_invalid']})"
            cell.fill = PatternFill("solid", fgColor="FEE2E2")
    _grade_legend(ws, r, 2)
    r += 2
    # 결론 메모 칸 (사람이 작성)
    ws.cell(r, 2, "결론 메모").font = Font(name=FONT, size=12, bold=True, color="1E3A5F")
    ws.cell(r, 4, "직접 작성 — 예: 'C는 BU 산포 증가, 자재 Lot 확인 중'").font = Font(name=FONT, size=9, color="9CA3AF")
    ws.merge_cells(start_row=r + 1, start_column=2, end_row=r + 4, end_column=18)
    memo = ws.cell(r + 1, 2)
    memo.alignment = Alignment(vertical="top", wrap_text=True)
    memo.font = Font(name=FONT, size=10)
    for rr in range(r + 1, r + 5):
        for cc in range(2, 19):
            cell = ws.cell(rr, cc)
            cell.fill = PatternFill("solid", fgColor="FFFBEB")
            cell.border = Border(left=_thin if cc == 2 else None, right=_thin if cc == 18 else None,
                                 top=_thin if rr == r + 1 else None, bottom=_thin if rr == r + 4 else None)
    _change_sheet(wb, flags, st, invalid_msg)

    step(28, "트렌드(거시) 그래프")
    # ---- 2. 트렌드(거시) — v0.8: 주제별 구역(번호 제목) · 한 구역 = 그래프 2장 나란히 · 맨 위 바로가기
    ws2 = wb.create_sheet("트렌드(거시)")
    ws2.sheet_view.showGridLines = False
    _grid(ws2)
    _title(ws2, "B2", "트렌드 그래프 — 이벤트 간 비교 (거시)",
           "같은 이벤트는 모든 그래프에서 같은 색 (최신 이벤트 = 파랑) · 박스플롯: 상자=사분위, 선=1.5×IQR, 점=이상치")
    _event_legend(ws2, 4, labels, [ev_colors[x] for x in labels])
    right2 = _col_at(ws2, _col_px(ws2, 1) + PAIR_W + GAP_PX)
    sections = []
    if "BU·WU" in metrics:
        sections.append(("BU·WU 분포", "bu_wu"))
        sections.append(("공정능력(Cp·Cpk) · NG율", "cpk"))
    if "White x/y" in metrics:
        sections.append(("White 색좌표", "xy"))
    if "White 휘도·CR" in metrics:
        sections.append(("White 휘도 · CR", "lv"))
    ws2.cell(5, 2, "바로가기").font = Font(name=FONT, size=9, bold=True, color="6B7280")
    toc2 = []
    for i, (name, _) in enumerate(sections):
        c = ws2.cell(5, 3 + i * 3, f"{'①②③④'[i]} {name}")
        c.font = Font(name=FONT, size=10, color="2563EB", underline="single")
        toc2.append(c)
    row = 7
    for i, ((name, key), toc) in enumerate(zip(sections, toc2)):
        toc.hyperlink = f"#'트렌드(거시)'!B{row}"
        row = _section(ws2, row, f"{'①②③④'[i]} {name}")
        hs = []
        if key == "bu_wu":
            bu_groups = {s["name"]: s["g"]["BU"].dropna() for s in stats if not s["ld"]}
            if bu_groups:
                hs.append(_img(ws2, CHARTS.boxplot_groups(bu_groups, "BU", SPECS["BU"][0], "BU 분포 (이벤트별)",
                                                          colors=[ev_colors[k] for k in bu_groups]), f"B{row}", PAIR_W))
            wu_groups = {s["name"]: s["g"]["WU"].dropna() for s in stats}
            hs.append(_img(ws2, CHARTS.boxplot_groups(wu_groups, "WU", SPECS["WU"][0], "WU 분포 (이벤트별)",
                                                      colors=[ev_colors[k] for k in wu_groups]),
                           f"{right2 if bu_groups else 'B'}{row}", PAIR_W))
        elif key == "cpk":
            series = {"WU Cp": [s["cw"].cp for s in stats], "WU Cpk": [s["cw"].cpk for s in stats],
                      "BU Cp": [np.nan if s["ld"] else s["cb"].cp for s in stats],
                      "BU Cpk": [np.nan if s["ld"] else s["cb"].cpk for s in stats]}
            hs.append(_img(ws2, CHARTS.cp_cpk_bars(labels, series, "Cp · Cpk 추이 (이벤트별)"), f"B{row}", PAIR_W))
            hs.append(_img(ws2, CHARTS.ng_rate_line(labels, [s["ng"] for s in stats], "NG율 추이 (WU<80 또는 BU<50)",
                                                    height=3.4), f"{right2}{row}", PAIR_W))
        elif key == "xy":
            models = [str(s["model"]) for s in stats]
            model = max(set(models), key=models.count) if models else ""
            typ = _typ(model, st)
            title = "White 색좌표 평균 이동 (GCS 원 안이면 OK)" if typ else f"White 색좌표 평균 이동 (모델 '{model}' Typ 미설정 → 원 생략)"
            hs.append(_img(ws2, CHARTS.white_xy(labels, [s["wx"] for s in stats], [s["wy"] for s in stats],
                                                typ, st["gcs"], title, colors=[ev_colors[x] for x in labels]),
                           f"B{row}", PAIR_W))
            # v0.5: 실제 측정점이 있는 영역 확대 — 이벤트별 분포(점)·평균 ± 2σ 타원으로 영역 차이 비교
            hs.append(_img(ws2, CHARTS.white_xy_cloud({s["name"]: (s["g"]["White_x"], s["g"]["White_y"]) for s in stats},
                                                      typ, st["gcs"], "White 색좌표 분포 확대 (점=측정 · 타원=평균±2σ)"),
                           f"{right2}{row}", PAIR_W))
        else:
            # v0.6: 휘도·CR도 BU/WU와 같은 박스플롯 (상자=사분위, 수염=1.5×IQR, 점=이상치)
            hs.append(_img(ws2, CHARTS.boxplot_groups({s["name"]: s["g"]["White_LV"] for s in stats}, "White 휘도", None,
                                                      "White 휘도 분포 (이벤트별)", unit="cd/m²",
                                                      colors=[ev_colors[x] for x in labels]), f"B{row}", PAIR_W))
            hs.append(_img(ws2, CHARTS.boxplot_groups({s["name"]: s["g"]["CR"] for s in stats}, "CR", None,
                                                      "CR 분포 (이벤트별)", unit="", colors=[ev_colors[x] for x in labels]),
                           f"{right2}{row}", PAIR_W))
        row += max(hs + [1]) + 1

    # ---- 3. 측정일별(미시) — v0.8: 이벤트마다 ① 측정일별 표(숫자 먼저) → ② BU·WU 박스플롯 → ③ Cp·Cpk 추이 → ④ 색좌표
    ws3 = wb.create_sheet("측정일별(미시)")
    ws3.sheet_view.showGridLines = False
    _grid(ws3)
    _title(ws3, "B2", "측정일별 비교 — 이벤트 안 (미시)",
           f"일자 평균이 이벤트 평균에서 {st['daily_mean_dev_sigma']}σ 이상 벗어나면 표시 · 당일 컨디션 편차 확인용")
    # v0.4: 맨 위 바로가기 + 이벤트마다 행 그룹(왼쪽 ＋/－ 로 접기, 그림도 같이 접힘)
    ws3.sheet_properties.outlinePr.summaryBelow = False
    ws3.cell(4, 2, "바로가기").font = Font(name=FONT, size=10, bold=True, color="1E3A5F")
    ws3.cell(4, 4, "이벤트를 접으려면 왼쪽 여백의 － 를 누르세요 (모두 접기: 위쪽 1, 모두 펼치기: 2)").font = \
        Font(name=FONT, size=9, color="6B7280")
    toc_cells = []
    for i, s in enumerate(stats):
        cc = ws3.cell(5, 2 + i * 3, f"■ {s['name']}")
        cc.font = Font(name=FONT, size=10, bold=True, color=_hex(ev_colors[s["name"]]), underline="single")
        toc_cells.append(cc)
    right3 = _col_at(ws3, _col_px(ws3, 1) + PAIR_W + GAP_PX)
    wide_w = sum(_col_px(ws3, k) for k in range(2, column_index_from_string(right3))) + PAIR_W
    row = 7
    for k_ev, (s, toc) in enumerate(zip(stats, toc_cells)):
        step(45 + 40 * k_ev / max(1, len(stats)), f"측정일별(미시) — {s['name']} ({k_ev + 1}/{len(stats)})")
        g = s["g"].copy()
        g["d"] = pd.to_datetime(g["측정일"]).dt.strftime("%m-%d")
        head = ws3.cell(row, 2, f"■ {s['name']}  ({s['period']})" + (f"  메모: {s['memo']}" if s["memo"] else ""))
        head.font = Font(name=FONT, size=13, bold=True, color=_hex(ev_colors[s["name"]]))
        for cc in range(2, 2 + 18):
            ws3.cell(row, cc).border = Border(bottom=Side(style="medium", color=_hex(ev_colors[s["name"]])))
        toc.hyperlink = f"#'측정일별(미시)'!B{row}"
        head_row = row
        row += 2
        days = sorted(g["d"].unique())
        daily = []
        for d in days:
            gd = g[g.d == d].sort_values("측정일시")
            daily.append((d, len(gd), capability(gd["WU"], "WU"), capability(gd["BU"], "BU", ld=s["ld"])))
        k = st["daily_mean_dev_sigma"]
        trows, tf = [], {}
        for i, (d, n, cw, cb) in enumerate(daily):
            dev_w = abs(cw.mean - s["cw"].mean) >= k * s["cw"].sigma_overall
            dev_b = (not s["ld"]) and abs(cb.mean - s["cb"].mean) >= k * s["cb"].sigma_overall
            trows.append([d, n, _r(cw.mean), _r(cw.cp), _r(cw.cpk), "N/A" if s["ld"] else _r(cb.mean),
                          "N/A" if s["ld"] else _r(cb.cp), "N/A" if s["ld"] else _r(cb.cpk),
                          "⚠ 일자 평균 이탈" if (dev_w or dev_b) else "정상"])
            for j, v in ((3, cw.cp), (4, cw.cpk)) + (() if s["ld"] else ((6, cb.cp), (7, cb.cpk))):
                tf[(i, j)] = grade(v)[1]
            if dev_w or dev_b:
                tf[(i, 8)] = "FEF3C7"
        row = _table(ws3, row, 2, ["측정일", "n", "WU 평균", "WU Cp", "WU Cpk", "BU 평균", "BU Cp", "BU Cpk", "판정"], trows, tf)
        _grade_legend(ws3, row, 2)
        row += 2
        hs = []
        if not s["ld"]:
            hs.append(_img(ws3, CHARTS.boxplot_groups({d: g.loc[g.d == d, "BU"].dropna() for d in days}, "BU", SPECS["BU"][0],
                                                      "BU 측정일별", highlight_last=False), f"B{row}", PAIR_W, True))
        hs.append(_img(ws3, CHARTS.boxplot_groups({d: g.loc[g.d == d, "WU"].dropna() for d in days}, "WU", SPECS["WU"][0],
                                                  "WU 측정일별", highlight_last=False),
                       f"{right3 if not s['ld'] else 'B'}{row}", PAIR_W, True))
        row += max(hs) + 1
        row += _img(ws3, CHARTS.daily_cpk_line(days, [x[2].cpk for x in daily], [np.nan if s["ld"] else x[3].cpk for x in daily],
                                               s["memo"], "측정일별 Cp · Cpk", wu_cp=[x[2].cp for x in daily],
                                               bu_cp=None if s["ld"] else [x[3].cp for x in daily], width=10.6, height=3.2),
                    f"B{row}", wide_w, True) + 1
        if "White x/y" in metrics:                     # v0.5: 측정일별 색좌표 이동 (GCS 원 기준 + 확대)
            typ = _typ(s["model"], st)
            dx = [g.loc[g.d == d, "White_x"].mean() for d in days]
            dy = [g.loc[g.d == d, "White_y"].mean() for d in days]
            t1 = "측정일별 White 색좌표 이동 (GCS 원)" if typ else "측정일별 White 색좌표 이동 (Typ 미설정)"
            hx = [_img(ws3, CHARTS.white_xy(days, dx, dy, typ, st["gcs"], t1), f"B{row}", PAIR_W, True),
                  _img(ws3, CHARTS.white_xy_cloud({d: (g.loc[g.d == d, "White_x"], g.loc[g.d == d, "White_y"]) for d in days},
                                                  typ, st["gcs"], "측정일별 색좌표 분포 확대 (점=측정 · 타원=평균±2σ)"),
                       f"{right3}{row}", PAIR_W, True)]
            row += max(hx) + 1
        ws3.row_dimensions.group(head_row + 1, row - 1, outline_level=1, hidden=False)
        row += 1

    step(87, "NG 이력 · Raw")
    # ---- 4. NG 이력
    ws4 = wb.create_sheet("NG 이력")
    ng_mask = (data["WU"] < SPECS["WU"][0]) | ((data["BU"] < SPECS["BU"][0]) & (data["LD"].astype(str) != "Y")) | \
              (data["판정"].astype(str).str.upper() == "NG")
    ng = data[ng_mask][["이벤트", "측정일", "LotID", "WU", "BU", "판정", "원본파일"]].sort_values(["이벤트", "측정일"])
    ws4.append(list(ng.columns))
    for rec in ng.itertuples(index=False):
        ws4.append([str(v) if isinstance(v, date) else v for v in rec])
    ws4.auto_filter.ref = f"A1:G{len(ng) + 1}"
    for col, w in zip("ABCDEFG", (14, 12, 48, 9, 9, 8, 46)):
        ws4.column_dimensions[col].width = w

    # ---- 5. Raw
    ws5 = wb.create_sheet("Raw")
    cols = ["이벤트", "매핑상태"] + [c for c in db.DATA_COLS if c in data.columns]
    raw = pd.concat([data.assign(분석제외=""), invalid.assign(분석제외="WU -100")], ignore_index=True)
    cols = cols[:2] + ["분석제외"] + cols[2:]
    ws5.append([c if c != "분석제외" else "분석 제외" for c in cols])
    data = raw
    for rec in data[cols].itertuples(index=False):
        ws5.append([None if (isinstance(v, float) and np.isnan(v)) else (str(v) if isinstance(v, date) else v) for v in rec])
    ws5.auto_filter.ref = f"A1:{ws5.cell(1, len(cols)).column_letter}{len(data) + 1}"

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    step(93, "엑셀 파일 저장 중")
    wb.save(out_path)
    step(100, "완료")
    log(f"✅ 리포트 저장: {Path(out_path).name}")
    return str(out_path)
