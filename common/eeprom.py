"""모델별 EEPROM 번지표 · 10진수 → Hex(16진수 글자)

번지표(EEPROM_번지표.json, exe 옆): {"models": {"모델코드": {"address": 59, "format": "auto"}}}
format: auto(파일을 보고 판단) / hex(이미 16진수) / dec(10진수 → 16진수로 변환)
"""
from __future__ import annotations

import json
import re
from pathlib import Path

import pandas as pd

from history_db import model_code

TABLE_NAME = "EEPROM_번지표.json"
DEFAULT_TABLE = {"VMA129BLAC01": {"address": 59, "format": "auto"},
                 "VDA129BLAC01": {"address": 59, "format": "auto"}}
FORMATS = ("auto", "hex", "dec")
MAX_ADDRESS = 255
VALUE, ADDR = "EEPROM_Value", "EEPROM_Addr"           # 정리 결과에 붙이는 열
COL_RE = re.compile(r"^EEPROM_\d+$")
HEX_RE = re.compile(r"^(?:0x)?([0-9a-f]+)$", re.I)
CODE_RE = re.compile(r"V[A-Z]{2}\d{3}[A-Z]{4}\d{2}")
DEC_RE = re.compile(r"^(\d+)(?:\.0+)?$")
HEX_SIGN_RE = re.compile(r"^(?:0x[0-9a-f]{1,2}|[0-9a-f]?[a-f]|[a-f][0-9a-f])$", re.I)   # 글자 A~F가 든 1바이트


# ------------------------------------------------------------------ 값 변환
def _text(value) -> str:
    return "" if value is None or pd.isna(value) else str(value).strip()


def detect_base(values) -> str | None:
    """'hex' / 'dec' / None(판단 불가). A~F가 있으면 hex, 100~255가 있으면 dec, 둘 다 있거나 없으면 추측하지 않음"""
    texts = {t for t in map(_text, values) if t}
    has_hex = any(HEX_SIGN_RE.match(t) for t in texts)
    has_dec = any(m and 100 <= int(m.group(1)) <= 255 for m in map(DEC_RE.match, texts))
    if has_hex == has_dec:
        return None
    return "hex" if has_hex else "dec"


def to_hex(value, base: str = "hex"):
    """두 자리 대문자 Hex 글자로. 변환할 수 없는 값은 그대로 둠 ('1e' → '1E', dec '27' → '1B')"""
    text = _text(value)
    if not text:
        return None
    if base == "dec":
        m = DEC_RE.match(text)
        return f"{int(m.group(1)):02X}" if m and int(m.group(1)) <= 255 else value
    m = HEX_RE.match(text)
    return m.group(1).upper().zfill(2) if m else value


# ------------------------------------------------------------------ 번지표
def _entry(code: str, item) -> dict:
    addr = item.get("address") if isinstance(item, dict) else None
    fmt = item.get("format", "auto") if isinstance(item, dict) else None
    if not isinstance(addr, int) or isinstance(addr, bool) or not 0 <= addr <= MAX_ADDRESS or fmt not in FORMATS:
        raise ValueError(f"EEPROM 번지표의 '{code}' 항목이 잘못되었습니다. "
                         'address는 숫자, format은 auto·hex·dec 중 하나여야 합니다 (예: {"address": 59, "format": "auto"})')
    return {"address": addr, "format": fmt}


def load_table(path) -> dict:
    """번지표 파일을 읽음. 없으면 기본 번지표로 만듦. 잘못된 내용이면 ValueError"""
    p = Path(path)
    if not p.exists():
        save_table(p, DEFAULT_TABLE)
    try:
        raw = json.loads(p.read_text(encoding="utf-8-sig"))
    except (UnicodeDecodeError, ValueError) as exc:
        raise ValueError(f"EEPROM 번지표를 읽지 못했습니다 (쉼표·괄호 확인): {p}\n{exc}") from exc
    models = raw.get("models") if isinstance(raw, dict) else None
    if not isinstance(models, dict):
        raise ValueError(f"EEPROM 번지표에 'models' 항목이 없습니다: {p}")
    return {str(code).strip().upper(): _entry(code, item) for code, item in models.items()}


def valid_code(code: str) -> bool:
    """LotID에서 찾는 모델 코드 형식인지 (예: VMA129BLAC01)"""
    return bool(CODE_RE.fullmatch(code or ""))


def save_table(path, table: dict) -> None:
    """번지표 저장. 잘못된 항목이 있으면 파일을 바꾸지 않고 ValueError"""
    checked = {code: _entry(code, item) for code, item in table.items()}
    p = Path(path)
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps({"models": checked}, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(p)


# ------------------------------------------------------------------ 고른 파일의 모델 · 번지
def _read_header(path, **kw) -> pd.DataFrame:
    if Path(path).suffix.lower() != ".csv":
        return pd.read_excel(path, dtype=str, **kw)
    try:
        return pd.read_csv(path, dtype=str, encoding="utf-8-sig", **kw)
    except UnicodeDecodeError:
        return pd.read_csv(path, dtype=str, encoding="cp949", **kw)


def file_info(path) -> dict:
    """색좌표 파일에 있는 모델 코드와 EEPROM 번지 목록 (읽지 못하면 빈 목록)"""
    empty = {"codes": [], "addresses": []}
    if not path or not Path(path).exists():
        return empty
    try:
        cols = [str(c) for c in _read_header(path, nrows=0).columns]
        ids = _read_header(path, usecols=["Panel_ID"])["Panel_ID"] if "Panel_ID" in cols else pd.Series(dtype=str)
    except Exception:
        return empty
    cleaned = ids.dropna().astype(str).str.replace(r"[\s_-]+", "", regex=True).str.upper()
    return {"codes": sorted(set(cleaned.map(model_code)) - {""}),
            "addresses": sorted(int(c.split("_")[1]) for c in cols if COL_RE.match(c))}


def missing_models(info: dict, table: dict) -> list[str]:
    """번지표에 없는 모델 코드 (EEPROM 열이 없는 파일이면 빈 목록)"""
    return [c for c in info["codes"] if c not in table] if info["addresses"] else []


# ------------------------------------------------------------------ 표에 적용
def _apply_model(part: pd.DataFrame, code: str, n: int, item: dict | None, cols: list[str]) -> tuple[pd.DataFrame, str]:
    """한 모델의 행들: EEPROM 열을 Hex로 바꾸고 번지표의 값을 뽑음"""
    base = item["format"] if item and item["format"] != "auto" else detect_base(part[cols].to_numpy().ravel())
    part = part.assign(**{c: part[c].map(lambda v: to_hex(v, base or "hex")).astype(object) for c in cols})
    note = {"dec": f" · 10진수 → Hex 변환 {n:,}건", "hex": ""}.get(
        base, " · ⚠ 10진수인지 Hex인지 판단할 수 없어 값을 바꾸지 않음 (번지표 format에 hex 또는 dec 지정)")
    if item is None:
        return part, f"⚠ {code or '모델코드 없음'} {n:,}건: EEPROM 번지표에 없어 값을 비웁니다 → 번지표에 추가하세요{note}"
    col = f"EEPROM_{item['address']}"
    if col not in cols:
        return part, f"⚠ {code} {n:,}건: 파일에 {col} 열이 없어 값을 비웁니다 (번지표 확인)"
    return part.assign(**{VALUE: part[col], ADDR: item["address"]}), f"EEPROM 번지 {item['address']} ({code}) {n:,}건{note}"


def apply(df: pd.DataFrame, table: dict) -> tuple[pd.DataFrame, list[str]]:
    """LotID의 모델코드로 번지를 찾아 EEPROM_Value·EEPROM_Addr 열을 붙임. 원본은 그대로. 반환 (새 표, 로그)"""
    cols = [c for c in df.columns if COL_RE.match(str(c))]
    if not cols or "Panel_ID" not in df:
        return df, []
    codes = df["Panel_ID"].map(model_code)
    out = df.assign(**{VALUE: pd.Series([None] * len(df), index=df.index, dtype=object),
                       ADDR: pd.Series([None] * len(df), index=df.index, dtype=object)})
    parts, logs = [], []
    for code, part in out.groupby(codes, sort=False):
        done, line = _apply_model(part, code, len(part), table.get(code), cols)
        parts.append(done.astype({VALUE: object, ADDR: object}))
        logs.append(line)
    return pd.concat(parts).loc[df.index] if parts else out, logs
