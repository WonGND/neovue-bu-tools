"""양식과 다른 모델(또는 모델 코드가 없는 LotID) 찾기 · 누적 DB에서 제외 (화면 없음)"""
from __future__ import annotations

from collections import Counter
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

import eeprom
from history_db import model_code, normalize_lot_id

NO_CODE = "모델 코드 없음"


def same_model(a: str, b: str) -> bool:
    """앞 세 글자(VDA·VMA 등)와 끝 두 자리 번호(01·02·03)만 다르면 같은 모델 (가운데 129BLAC로 비교)"""
    return bool(a and b) and a[3:-2] == b[3:-2]


def template_code(path) -> str:
    """양식의 모델 코드 (R3). 읽지 못하면 빈 글자"""
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return ""
    try:
        return model_code(str(wb.worksheets[0]["R3"].value or ""))
    finally:
        wb.close()


def _lots(path) -> set[str]:
    if not path or not Path(path).exists():
        return set()
    try:
        ids = eeprom.read_text(path, usecols=["Panel_ID"])["Panel_ID"]
    except Exception:                          # 열이 없거나 못 읽는 파일은 실행 때 원래대로 알림
        return set()
    return {normalize_lot_id(v) for v in ids.dropna()} - {""}


def all_lots(paths) -> set[str]:
    return set().union(*map(_lots, paths))


def base_code(lots, code: str) -> str:
    """기준 모델: 양식 코드. 없으면 가장 많은 모델"""
    found = Counter(filter(None, map(model_code, lots)))
    return code or (found.most_common(1)[0][0] if found else "")


def find_other(paths, code: str) -> dict[str, int]:
    """{다른 모델 코드 또는 '모델 코드 없음': LotID 수}. 색좌표·LMK6에 같이 있는 LotID는 한 번만 셈"""
    lots = all_lots(paths)
    base = base_code(lots, code)
    if not base:
        return {}
    codes = Counter(model_code(lot) for lot in lots)
    return {c or NO_CODE: n for c, n in sorted(codes.items()) if not same_model(c, base)}


def summary(counts: dict[str, int]) -> str:
    return " · ".join(f"{c} {n:,}개" for c, n in counts.items())


def keep_same(rows: pd.DataFrame, code: str) -> tuple[pd.DataFrame, dict[str, int]]:
    """DB에 넣을 행에서 다른 모델을 뺌 → (남은 행, 뺀 모델별 개수)"""
    codes = rows["LotID"].map(model_code)
    same = codes.map(lambda c: same_model(c, code)).astype(bool)
    dropped = Counter(c or NO_CODE for c in codes[~same])
    return rows[same], dict(sorted(dropped.items()))
