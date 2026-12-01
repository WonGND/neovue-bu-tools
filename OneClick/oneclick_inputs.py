"""Tool A 입력 파일 다루기 (화면 없음): 짝 파일 찾기 · 날짜가 바뀌면 따라가기 · EEPROM Hex · 여러 날짜 연속 정리"""
from __future__ import annotations

import os
import re
from pathlib import Path

import pandas as pd

from eeprom import HEX_RE, to_hex

# 색좌표 파일 이름은 호기마다 다름 — 4호기 CA410DataLog, 3호기 LVDataLog
NAME_KEYS = {"CA410": ("ca410", "lvdatalog"), "LMK6": ("lmk6",)}
LABELS = {"CA410": "색좌표(CA410/LV)", "LMK6": "LMK6(BU/WU)"}
DATA_EXTS = (".csv", ".xlsx", ".xls")
RESULT_PREFIX = "Daily data 통합정리_"
SKIP_DIR_PREFIX = "BU Image"              # 이미지 수천 장이 든 폴더는 훑지 않음


# ------------------------------------------------------------------ EEPROM (16진수 글자)
normalize_hex = to_hex


def hex_summary(df, col: str) -> str:
    """처리 로그용 한 줄: 건수 · 빈 값 · Hex 아님 · 읽기 확인(Verify)이 OK가 아닌 건수"""
    values = df[col]
    blank = values.isna() | (values.astype(str).str.strip() == "")
    bad = ~blank & ~values.astype(str).str.match(HEX_RE)
    text = f"{col} Hex 정리: {int((~blank & ~bad).sum()):,}건"
    if blank.any():
        text += f" · 빈 값 {int(blank.sum()):,}건"
    if bad.any():
        text += f" · ⚠ Hex가 아닌 값 {int(bad.sum()):,}건"
    if "EEPROM_Verify" in df:
        ng = int((df["EEPROM_Verify"].astype(str).str.strip().str.upper() != "OK").sum())
        if ng:
            text += f" · ⚠ EEPROM_Verify가 OK가 아님 {ng:,}건 (값 확인 필요)"
    return text


# ------------------------------------------------------------------ 파일 종류 · 짝 파일
def sniff_kind(path) -> str | None:
    """파일 열 이름으로 설비 종류 추정: 'CA410'(색좌표) / 'LMK6'(BU·WU) / None (칸을 바꿔 넣었는지 바로 알림)"""
    try:
        ext = os.path.splitext(path)[1].lower()
        if ext == ".csv":
            cols = None
            for enc in ("utf-8-sig", "cp949"):
                try:
                    cols = pd.read_csv(path, nrows=0, encoding=enc).columns
                    break
                except UnicodeDecodeError:
                    continue
        else:
            cols = pd.read_excel(path, nrows=0).columns
    except Exception:
        return None
    names = {str(c).strip() for c in (cols if cols is not None else [])}
    if names & {"White_Uniformity", "Black_Uniformity"}:
        return "LMK6"
    if names & {"Red_X", "White_SX", "White_LV"}:
        return "CA410"
    return None


def is_raw_log(name: str, kind: str) -> bool:
    """설비 원본 파일인지 — 이 툴이 만든 *_cleaned 파일과 엑셀 잠금 파일(~$)은 제외"""
    low = name.lower()
    return (low.endswith(DATA_EXTS) and not low.startswith("~$") and "_cleaned" not in low
            and any(k in low for k in NAME_KEYS.get(kind, (kind.lower(),))))


def find_pair(path, want: str) -> str | None:
    """색좌표(CA410/LV) 파일을 고르면 같은 폴더에서 짝이 되는 LMK6 파일(또는 반대)을 찾음.
    파일 이름의 날짜·접미사가 같은 것을 우선, 없으면 그 폴더에 하나뿐인 것"""
    folder, name = os.path.split(path)
    stem = os.path.splitext(name)[0]
    key = re.sub(r"^(CA410|LMK6|LV)[_\- ]*(DataLog)?[_\- ]*", "", stem, flags=re.I)
    try:
        cands = [os.path.join(folder, f) for f in sorted(os.listdir(folder)) if is_raw_log(f, want)]
    except OSError:
        return None
    if key:
        same = [c for c in cands if key.lower() in os.path.basename(c).lower()]
        if len(same) == 1:
            return same[0]
    return cands[0] if len(cands) == 1 else None


# ------------------------------------------------------------------ 파일을 고르면 짝 파일·저장 폴더가 따라감
def empty_inputs() -> dict:
    return {"CA410": "", "LMK6": "", "save_dir": "", "auto": frozenset()}


def _same_dir(a: str, b: str) -> bool:
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def select_input(state: dict, kind: str, path: str) -> tuple[dict, list[str]]:
    """kind 칸에 path를 골랐을 때의 새 상태와 로그. 'auto' = 툴이 자동으로 채운 칸"""
    other = "LMK6" if kind == "CA410" else "CA410"
    folder = os.path.dirname(path)
    auto = frozenset(state["auto"]) - {kind}
    logs = [f"{LABELS[kind]} 파일 {'변경' if state[kind] else '선택'}: {path}"]
    other_path = state[other]
    pair = find_pair(path, other)
    if pair and sniff_kind(pair) not in (other, None):
        pair = None
    moved = bool(other_path) and not _same_dir(os.path.dirname(other_path), folder)
    if pair and (not other_path or moved):
        logs.append(f"같은 폴더의 {LABELS[other]} 파일로 자동 {'변경' if other_path else '설정'}: {pair}")
        other_path, auto = pair, auto | {other}
    elif moved and other in auto:
        logs.append(f"⚠ 새 폴더에서 {LABELS[other]} 파일을 찾지 못해 칸을 비웠습니다 (이전: {other_path})")
        other_path, auto = "", auto - {other}
    elif moved:
        logs.append(f"⚠ {LABELS[other]} 파일이 다른 폴더에 있습니다. 날짜가 맞는지 확인하세요: {other_path}")
    save_dir = state["save_dir"]
    if not save_dir or not _same_dir(save_dir, folder):
        logs.append(f"저장 폴더 경로가 자동으로 {'변경' if save_dir else '설정'}되었습니다: {folder}")
        save_dir = folder
    return {kind: path, other: other_path, "save_dir": save_dir, "auto": auto}, logs


# ------------------------------------------------------------------ 여러 날짜 연속 정리
def _natural(text: str) -> list:
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", text)]


def _day_info(folder: Path, name: str, files: list[str]) -> dict | None:
    logs = {k: [f for f in files if f.lower().endswith(".csv") and is_raw_log(f, k)] for k in NAME_KEYS}
    if not any(logs.values()):
        return None
    problems = []
    for kind, found in logs.items():
        if not found:
            problems.append(f"{LABELS[kind]} 없음")
        elif len(found) > 1:
            problems.append(f"{LABELS[kind]} {len(found)}개 (하나만 있어야 함)")
    pick = {k: str(folder / v[0]) if len(v) == 1 else "" for k, v in logs.items()}
    return {"name": name, "folder": str(folder), "CA410": pick["CA410"], "LMK6": pick["LMK6"],
            "ready": not problems, "done": any(f.startswith(RESULT_PREFIX) for f in files),
            "note": " · ".join(problems)}


def scan_days(root, depth: int = 2) -> list[dict]:
    """root 아래(월 폴더 → 날짜 폴더까지)에서 설비 CSV가 든 날짜 폴더 목록"""
    root = Path(root)
    days = []
    for dirpath, dirnames, filenames in os.walk(root):
        rel = Path(dirpath).relative_to(root)
        level = len(rel.parts)
        dirnames[:] = [] if level >= depth else [d for d in dirnames if not d.startswith((SKIP_DIR_PREFIX, "."))]
        info = _day_info(Path(dirpath), rel.as_posix() if level else root.name, filenames)
        if info:
            days.append(info)
    return sorted(days, key=lambda d: _natural(d["name"]))


def _run_day(day: dict, opts: dict, process, detect_ld, log, progress) -> dict:
    result = {"name": day["name"], "ok": False, "ld": False, "out": None, "db": None, "error": ""}
    try:
        ld = detect_ld(day["LMK6"])
        if ld:
            log("데이터 검사: BU 값이 모두 같음 → LD 모델로 처리")
        res = process({**opts, "ca_path": day["CA410"], "lmk_path": day["LMK6"], "save_dir": day["folder"], "ld": ld},
                      log, progress)
        error = res.get("db_error") or ""
        return {**result, "ok": not error, "ld": ld, "out": res.get("out_path"), "db": res.get("db"), "error": error}
    except Exception as exc:                   # 한 날짜가 실패해도 다음 날짜는 계속
        log(f"❌ {day['name']} 실패: {exc}")
        return {**result, "error": str(exc) or type(exc).__name__}


def run_batch(days, opts: dict, process, detect_ld, log, on_day=None, progress=None, stop=None) -> list[dict]:
    """날짜 폴더를 차례로 정리. 결과는 각 날짜 폴더에 저장. on_day(순번, 전체, 결과)는 한 날짜가 끝날 때마다"""
    results, total = [], len(days)
    for i, day in enumerate(days, 1):
        if stop and stop():
            log("연속 정리를 중지했습니다.")
            break
        log(f"━━ [{i}/{total}] {day['name']} 시작 · 저장 폴더: {day['folder']}")
        step = None
        if progress:
            def step(pct, text, _i=i, _name=day["name"]):
                progress((_i - 1 + pct / 100) / total * 100, f"[{_i}/{total}] {_name} · {text}")
        result = _run_day(day, opts, process, detect_ld, log, step)
        results = [*results, result]
        if on_day:
            on_day(i, total, result)
    return results
