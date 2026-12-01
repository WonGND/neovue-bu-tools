"""Tool B 입력 폴더 다루기 (화면 없음): 이미지·측정 데이터 짝 찾기 · 날짜가 바뀌면 따라가기 · 날짜 폴더 찾기"""
from __future__ import annotations

import os
from pathlib import Path

from batch import scan_folders

IMAGE_DIR = "BU Image"
LMK_CSV = "LMK6DataLog.csv"
RESULT_PREFIX = "BU_Image 정리_"
OLD_REPORT = os.path.join("BU Image_LotID_latest_v1_cropped_v1", "crop_report.xlsx")   # v0.8.1 이전 결과
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp")


def empty_inputs() -> dict:
    return {"image": "", "data": "", "save_dir": "", "auto": frozenset()}


def _same_dir(a: str, b: str) -> bool:
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def _has_csv(folder) -> bool:
    try:
        return any(f.lower() == LMK_CSV.lower() for f in os.listdir(folder))
    except OSError:
        return False


def _with_save_dir(state: dict, folder: str, logs: list[str]) -> tuple[dict, list[str]]:
    old = state["save_dir"]
    if old and _same_dir(old, folder):
        return state, logs
    return ({**state, "save_dir": folder},
            [*logs, f"저장 폴더 경로가 자동으로 {'변경' if old else '설정'}되었습니다: {folder}"])


def select_image(state: dict, path: str) -> tuple[dict, list[str]]:
    """이미지 폴더를 골랐을 때의 새 상태와 로그. 날짜 폴더를 고르면 그 안의 BU Image를 씀"""
    logs = []
    inner = os.path.join(path, IMAGE_DIR)
    if os.path.isdir(inner):
        logs.append(f"고른 폴더 안의 {IMAGE_DIR} 폴더를 사용합니다.")
        path = inner
    day = os.path.dirname(path)
    logs.append(f"BU Image 폴더 {'변경' if state['image'] else '선택'}: {path}")
    data, auto = state["data"], frozenset(state["auto"]) - {"image"}
    moved = bool(data) and not _same_dir(data, day)
    if _has_csv(day) and (not data or moved):
        logs.append(f"같은 날짜의 측정 데이터 폴더로 자동으로 {'변경' if data else '설정'}되었습니다: {day}")
        data, auto = day, auto | {"data"}
    elif moved and "data" in auto:
        logs.append(f"⚠ 새 날짜 폴더에서 {LMK_CSV}를 찾지 못해 측정 데이터 칸을 비웠습니다 (이전: {data})")
        data, auto = "", auto - {"data"}
    elif moved:
        logs.append(f"⚠ 측정 데이터가 다른 폴더에 있습니다. 날짜가 맞는지 확인하세요: {data}")
    return _with_save_dir({**state, "image": path, "data": data, "auto": auto}, day, logs)


def select_data(state: dict, path: str) -> tuple[dict, list[str]]:
    """측정 데이터 폴더를 골랐을 때. 그 안에 BU Image가 있으면 이미지 폴더도 따라감"""
    logs = [f"측정 데이터 폴더 {'변경' if state['data'] else '선택'}: {path}"]
    image, auto = state["image"], frozenset(state["auto"]) - {"data"}
    new = {**state, "data": path, "auto": auto}
    inner = os.path.join(path, IMAGE_DIR)
    moved = bool(image) and not _same_dir(os.path.dirname(image), path)
    if os.path.isdir(inner) and (not image or moved):
        logs.append(f"같은 날짜의 BU Image 폴더로 자동으로 {'변경' if image else '설정'}되었습니다: {inner}")
        return _with_save_dir({**new, "image": inner, "auto": auto | {"image"}}, path, logs)
    if moved:
        logs.append(f"⚠ BU Image가 다른 폴더에 있습니다. 날짜가 맞는지 확인하세요: {image}")
    return new, logs


def mismatch_note(state: dict) -> str:
    """이미지와 측정 데이터의 날짜 폴더가 다르면 안내 문구, 같으면 빈 문자열"""
    if not state["image"] or not state["data"] or _same_dir(os.path.dirname(state["image"]), state["data"]):
        return ""
    return f"⚠ BU Image와 측정 데이터가 다른 폴더입니다. 날짜가 맞는지 확인하세요 ({state['image']} / {state['data']})"


def folder_summary(image: str, data: str) -> str:
    """고른 폴더 미리보기: 이미지·Lot ID 폴더 개수, 측정 CSV 유무"""
    n_dir = n_img = 0
    for dirpath, _dirs, files in os.walk(image):
        k = sum(1 for f in files if f.lower().endswith(IMAGE_EXTS))
        n_img += k
        n_dir += bool(k and dirpath != image)
    if not n_dir:
        return "⚠ 이미지가 든 Lot ID 폴더가 없습니다 — 한 단계 위·아래 폴더인지 확인하세요"
    csv = "측정 CSV(LMK6) 있음" if data and _has_csv(data) else "⚠ 측정 폴더 바로 아래에 LMK6DataLog.csv 없음 (하위 폴더에서 찾음)"
    return f"Lot ID 폴더 {n_dir:,}개 · 이미지 {n_img:,}장 · {csv}"


def _day_info(folder: Path, name: str, dirs: list[str], files: list[str]) -> dict | None:
    if IMAGE_DIR not in dirs:
        return None
    ready = any(f.lower() == LMK_CSV.lower() for f in files)
    done = any(f.startswith(RESULT_PREFIX) for f in files) or (folder / OLD_REPORT).exists()
    return {"name": name, "folder": str(folder), "image": str(folder / IMAGE_DIR), "data": str(folder),
            "ready": ready, "done": done, "note": "" if ready else f"{LMK_CSV} 없음"}


def scan_days(root) -> list[dict]:
    """root 아래에서 BU Image 폴더가 있는 날짜 폴더 목록"""
    return scan_folders(root, _day_info)
