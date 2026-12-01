"""BU_Image 정리 엑셀의 추가 시트: NG(규격 미달만 이미지와 함께) · 누락(측정값·이미지 짝이 안 맞는 LotID)"""
from __future__ import annotations

from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from capability import is_constant, is_invalid_wu

NG_SHEET, MISSING_SHEET = "NG", "누락"
NO_IMAGE, NO_MEASURE = "이미지 없음", "측정값 없음"
HEAD_FILL = PatternFill("solid", fgColor="1E3A5F")
BAD_FILL = PatternFill("solid", fgColor="FEF3C7")
NO_IMAGES = {"BU": None, "WU": None}


# ------------------------------------------------------------------ 찾기
def find_ng(measurements: dict, value_of, bu_min: float, wu_min: float) -> list[dict]:
    """규격 미달 LotID (기준에서 많이 벗어난 순). WU -100은 측정 이상으로 구분, LD 모델(BU 전부 같음)은 BU 제외"""
    rows = [(key, m, value_of(m.get("black_uniformity")), value_of(m.get("white_uniformity")))
            for key, m in measurements.items()]
    bus = [bu for _, _, bu, _ in rows if isinstance(bu, float)]
    ld = len(bus) > 1 and is_constant(bus)
    out = []
    for key, m, bu, wu in rows:
        bad_bu = not ld and isinstance(bu, float) and bu < bu_min
        invalid = isinstance(wu, float) and bool(is_invalid_wu([wu])[0])
        bad_wu = isinstance(wu, float) and not invalid and wu < wu_min
        reasons = [t for on, t in ((bad_bu, f"BU < {bu_min:g}"), (bad_wu, f"WU < {wu_min:g}"),
                                   (invalid, "WU -100 (측정 이상)")) if on]
        if reasons:
            gap = max(bu_min - bu if bad_bu else 0, wu_min - wu if bad_wu else 0)
            out.append({"key": key, "lot": m.get("lot_id", key), "reason": " · ".join(reasons), "judge": m.get("judge", ""),
                        "BU": bu, "WU": wu, "bad": {"BU": bad_bu, "WU": bad_wu or invalid}, "gap": gap})
    return sorted(out, key=lambda r: (-r["gap"], r["lot"]))


def find_missing(measurements: dict, grouped: dict, keys_by_lot: dict) -> list[tuple[str, str]]:
    """(LotID, 구분) 목록. keys_by_lot = 이미지 LotID → 짝이 되는 측정 키 (없으면 빈 글자)"""
    lots = {lot: kinds for lot, kinds in grouped.items() if any(kinds.values())}
    seen = {keys_by_lot.get(lot, "") for lot in lots}
    out = [(m.get("lot_id", key), NO_IMAGE) for key, m in measurements.items() if key not in seen]
    out += [(lot, NO_MEASURE) for lot in lots if not keys_by_lot.get(lot)]
    out += [(lot, f"{kind} {NO_IMAGE}") for lot, kinds in lots.items() for kind in ("BU", "WU") if not kinds[kind]]
    return sorted(out, key=lambda r: (r[1], r[0]))


# ------------------------------------------------------------------ 시트
def _header(ws, titles, widths):
    for c, (title, width) in enumerate(zip(titles, widths), 1):
        cell = ws.cell(1, c, title)
        cell.font, cell.fill = Font(bold=True, color="FFFFFF"), HEAD_FILL
        ws.column_dimensions[get_column_letter(c)].width = width
    ws.freeze_panes = "A2"


def add_ng_sheet(wb, rows: list[dict], images_by_key: dict, make_image) -> None:
    """맨 앞에 NG 시트를 넣고, 파일을 열면 이 시트부터 보이게"""
    ws = wb.create_sheet(NG_SHEET, 0)
    _header(ws, ("LotID", "사유", "판정", "BU data", "BU Image", "WU data", "WU Image"), (50, 26, 10, 12, 36, 12, 36))
    if not rows:
        ws["A2"] = "규격 미달 없음"
    for r, row in enumerate(rows, 2):
        for c, v in ((1, row["lot"]), (2, row["reason"]), (3, row["judge"]), (4, row["BU"]), (6, row["WU"])):
            ws.cell(r, c, v)
        height = 25
        for kind, value_col, image_col in (("BU", 4, "E"), ("WU", 6, "G")):
            if row["bad"][kind]:
                ws.cell(r, value_col).fill = BAD_FILL
            img = make_image(images_by_key.get(row["key"], NO_IMAGES)[kind])
            if img:
                ws.add_image(img, f"{image_col}{r}")
                height = max(height, int(img.height * 0.75))
        ws.row_dimensions[r].height = height
    wb.active = 0
    for sheet in wb.worksheets:                  # 여러 시트가 묶여 선택되지 않게
        sheet.sheet_view.tabSelected = sheet is ws


def add_missing_sheet(wb, rows: list[tuple[str, str]]) -> None:
    ws = wb.create_sheet(MISSING_SHEET)
    _header(ws, ("LotID", "구분"), (50, 20))
    if not rows:
        ws["A2"] = "누락 없음"
    for r, values in enumerate(rows, 2):
        for c, v in enumerate(values, 1):
            ws.cell(r, c, v)
    if rows:
        ws.auto_filter.ref = f"A1:B{len(rows) + 1}"


# ------------------------------------------------------------------ 로그
def ng_summary(rows: list[dict]) -> str:
    n = {k: sum(k in r["reason"] for r in rows) for k in ("BU <", "WU <", "WU -100")}
    return f"NG {len(rows):,}개 (BU 미달 {n['BU <']:,} · WU 미달 {n['WU <']:,} · WU -100 {n['WU -100']:,})"


def missing_summary(rows: list[tuple[str, str]]) -> str:
    names = sorted({kind for _, kind in rows})
    return f"누락 {len(rows):,}건" + (" (" + " · ".join(f"{k} {sum(x == k for _, x in rows):,}" for k in names) + ")" if rows else "")
