import csv
import io
import json
import os
import re
import threading
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

import sys

import numpy as np
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import PatternFill
from PIL import Image

# v0.6: 공용 모듈(common/) 경로 — 소스 실행 시 ../common, exe는 spec에서 함께 묶음
_HERE = Path(__file__).resolve().parent
for _p in (_HERE.parent / "common", _HERE / "common"):
    if _p.exists() and str(_p) not in sys.path:
        sys.path.insert(0, str(_p))
TOOL_VERSION = "v0.9.1"
DEFAULT_THRESHOLD, DEFAULT_PADDING = 12, 20
RESULT_PREFIX = "BU_Image 정리_"          # v0.9.0: 결과 엑셀 이름 = BU_Image 정리_날짜_시간.xlsx

# 처리 대상 이미지 확장자
ALLOWED_EXTENSIONS = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp")
# 파일명에서 LotID/종류(BU, WU)를 뽑기 위한 패턴
LOT_PATTERN = re.compile(r"^(?P<lotid>.+)_(?P<kind>BU|WU)_\d+$", re.IGNORECASE)
DATA_FILE_PATTERN = "LMK6DataLog.csv"
BU_SPEC_MIN = 50.0
WU_SPEC_MIN = 80.0
BU_GRID_COLS = 48
BU_GRID_ROWS = 27
MODEL_NAME_CANDIDATES = (
    "Model_Name", "ModelName", "Model", "RecipeName", "Recipe", "Product", "Product_Name",
)
LOT_ID_CANDIDATES = ("Panel_ID", "LotID", "Lot_ID", "PanelID", "Panel Id")
# v0.8: 이 툴이 만드는 결과 폴더 이름 끝 — 측정 CSV·폴더 미리보기에서 훑지 않음 (이미지 수천 장)
# (_LotID_latest_v1 폴더는 v0.8.1부터 만들지 않음 — 이전 버전이 남긴 폴더를 건너뛰려고 이름만 유지)
OUTPUT_DIR_SUFFIXES = ("_LotID_latest_v1", "_LotID_latest_v1_cropped_v1")
SOURCE_DIR, CROPPED_DIR = "BU Image", "BU_Image 정리_이미지"      # v0.9.1: 잘린 이미지 폴더 이름
CROP_CACHE_NAME = ".crop_cache.json"      # v0.8: 이전 실행의 자르기 결과 기억 (같은 원본·같은 설정이면 다시 안 자름)
CROP_CACHE_VERSION = 1
THUMB_WIDTH_PX = 240                       # 엑셀 결과 시트에 넣는 이미지 폭


def is_output_dir(name: str) -> bool:
    return name.endswith(OUTPUT_DIR_SUFFIXES) or name.startswith(CROPPED_DIR)


def cropped_folder(image_root: Path) -> Path:
    """잘린 이미지 폴더. BU Image가 아닌 이름의 폴더끼리는 결과가 섞이지 않게 이름을 붙임"""
    name = CROPPED_DIR if image_root.name == SOURCE_DIR else f"{CROPPED_DIR}_{image_root.name}"
    return image_root.parent / name


def walk_files(root: Path, skip_output_dirs: bool = False):
    """os.walk 한 번으로 모든 파일 경로를 돌려줌 (rglob을 확장자마다 반복하지 않도록)"""
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames.sort()
        if skip_output_dirs:
            dirnames[:] = [d for d in dirnames if not is_output_dir(d)]
        base = Path(dirpath)
        for name in sorted(filenames):
            yield base / name

class PipelineCancelled(Exception):
    pass

def resized_png_bytes(image_path: Path, max_width_px: int) -> bytes | None:
    """엑셀에 넣을 축소 이미지(PNG) — v0.8부터 자르기 작업 스레드에서 미리 만들어 둠"""
    if not image_path.exists():
        return None
    try:
        with Image.open(image_path) as img:
            w, h = img.size
            if w > max_width_px:
                ratio = max_width_px / w
                new_w, new_h = int(w * ratio), int(h * ratio)
                img = img.resize((new_w, new_h), Image.Resampling.LANCZOS)

            img_byte_arr = io.BytesIO()
            img.save(img_byte_arr, format="PNG")
            return img_byte_arr.getvalue()
    except Exception as e:
        print(f"Error resizing image {image_path}: {e}")
        return None


def xl_image_from_bytes(data: bytes | None) -> XLImage | None:
    return XLImage(io.BytesIO(data)) if data else None


def get_resized_xl_image(image_path: Path, max_width_px: int) -> XLImage | None:
    return xl_image_from_bytes(resized_png_bytes(image_path, max_width_px))

def tick_if(tick, current: int, total: int) -> None:
    if tick and total > 0:
        tick(current, total)

def ensure_not_cancelled(cancel_check=None) -> None:
    if cancel_check and cancel_check():
        raise PipelineCancelled("사용자 요청으로 작업이 중지되었습니다.")

def parse_lot_kind(filename: str) -> tuple[str, str]:
    match = LOT_PATTERN.search(filename)
    if match:
        return match.group("lotid"), match.group("kind").upper()
    return filename, "UNKNOWN"

def normalize_lot_id(value) -> str:
    text = "" if value is None else str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return re.sub(r"[\s_-]+", "", text).upper()

def first_row_value(row: dict, candidates: tuple[str, ...]) -> str:
    for key in candidates:
        value = row.get(key)
        if value is not None and str(value).strip():
            return str(value).strip()
    return ""

def parse_lmk_time(value, fallback_path: Path) -> datetime:
    raw = "" if value is None else str(value).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y.%m.%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"):
        try:
            return datetime.strptime(raw, fmt)
        except ValueError:
            pass
    return datetime.fromtimestamp(fallback_path.stat().st_mtime)

def iter_csv_dict_rows(csv_path: Path):
    encodings = ("utf-8-sig", "cp949", "euc-kr", "utf-8")
    last_error = None
    for encoding in encodings:
        try:
            with csv_path.open("r", encoding=encoding, newline="") as f:
                return list(csv.DictReader(f))
        except UnicodeDecodeError as exc:
            last_error = exc
    raise UnicodeDecodeError(
        getattr(last_error, "encoding", "unknown"),
        getattr(last_error, "object", b""),
        getattr(last_error, "start", 0),
        getattr(last_error, "end", 1),
        f"{csv_path} 파일 인코딩을 읽지 못함",
    )

def collect_latest_lotid_folders(integrated_root: Path, cancel_check=None, log=print, tick=None) -> tuple[dict[str, Path], list[dict]]:
    lotid_folders = [d for d in integrated_root.iterdir() if d.is_dir()]
    total = len(lotid_folders)
    log("이미지 폴더 확인 중...")

    latest_by_lotid: dict[str, Path] = {}
    all_rows = []

    for idx, folder in enumerate(lotid_folders, start=1):
        ensure_not_cancelled(cancel_check)
        lot_id = folder.name
        created_time = folder.stat().st_ctime
        
        row = {
            "lot_id": lot_id,
            "folder_path": str(folder),
            "created_time": datetime.fromtimestamp(created_time).strftime("%Y-%m-%d %H:%M:%S"),
        }

        if lot_id not in latest_by_lotid or created_time > latest_by_lotid[lot_id].stat().st_ctime:
            latest_by_lotid[lot_id] = folder

        all_rows.append(row)
        if idx == 1 or idx % 50 == 0 or idx == total:
            tick_if(tick, idx, total)

    return latest_by_lotid, all_rows

def collect_latest_measurements(data_root: Path, cancel_check=None, log=print, tick=None, csv_files=None) -> tuple[dict[str, dict], list[dict]]:
    target = DATA_FILE_PATTERN.lower()
    if csv_files is None:                         # 파일을 직접 정하지 않았으면 폴더에서 찾음
        csv_files = [f for f in walk_files(data_root, skip_output_dirs=True) if f.name.lower() == target]
    total = len(csv_files)
    log("측정 CSV 읽는 중...")

    latest_measurements: dict[str, dict] = {}
    all_measurement_rows = []
    if total == 0:
        log("   ⚠ 측정 CSV를 찾지 못해서 판정/BU/WU data는 공란으로 둡니다.")
        return latest_measurements, all_measurement_rows

    for idx, csv_path in enumerate(csv_files, start=1):
        ensure_not_cancelled(cancel_check)
        try:
            for row_data in iter_csv_dict_rows(csv_path):
                lot_id = first_row_value(row_data, LOT_ID_CANDIDATES)
                if not lot_id:
                    continue

                time_str = str(row_data.get("Time", "")).strip()
                time_val = parse_lmk_time(time_str, csv_path)

                m_row = {
                    "lot_id": lot_id,
                    "judge": str(row_data.get("Judge", "")).strip(),
                    "black_uniformity": str(row_data.get("Black_Uniformity", "")).strip(),
                    "white_uniformity": str(row_data.get("White_Uniformity", "")).strip(),
                    "time_raw": time_val,
                    "time_str": time_str,
                    "model_name": first_row_value(row_data, MODEL_NAME_CANDIDATES),
                    "source_file": str(csv_path),
                }

                normalized_lot_id = normalize_lot_id(lot_id)
                if (
                    normalized_lot_id not in latest_measurements
                    or time_val > latest_measurements[normalized_lot_id]["time_raw"]
                ):
                    latest_measurements[normalized_lot_id] = m_row
                all_measurement_rows.append(m_row)
        except Exception as exc:
            log(f"   ⚠ CSV 읽기 실패: {csv_path} ({exc})")

        if idx == 1 or idx % 50 == 0 or idx == total:
            tick_if(tick, idx, total)

    log(f"   측정 CSV 대상 파일: {total}개 · Lot ID {len(latest_measurements):,}개 (측정 {len(all_measurement_rows):,}건 중 최신)")
    return latest_measurements, all_measurement_rows

def find_measurement(lot_id: str, latest_measurements: dict[str, dict]) -> dict:
    normalized = normalize_lot_id(lot_id)
    if normalized in latest_measurements:
        return latest_measurements[normalized]
    for key, measurement in latest_measurements.items():
        if normalized and (normalized in key or key in normalized):
            return measurement
    return {}

def excel_measurement_value(value):
    text = "" if value is None else str(value).strip()
    if not text:
        return ""
    try:
        return float(text)
    except ValueError:
        return text

def find_non_black_bbox(img: Image.Image, threshold: int = 12) -> tuple[int, int, int, int] | None:
    """임계값보다 밝은 픽셀의 경계 (x_min, y_min, x_max, y_max, 끝 포함).
    v0.8: numpy 좌표 배열 대신 PIL 내장 getbbox — 같은 결과, 큰 이미지에서 수십 배 빠름"""
    lut = [255 if v > threshold else 0 for v in range(256)]
    box = img.convert("L").point(lut).getbbox()
    if box is None:
        return None
    return (box[0], box[1], box[2] - 1, box[3] - 1)

def _load_crop_cache(cropped_root: Path, threshold: int, padding: int) -> dict:
    path = cropped_root / CROP_CACHE_NAME
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    if data.get("v") != CROP_CACHE_VERSION or data.get("threshold") != threshold or data.get("padding") != padding:
        return {}                                 # 설정이 바뀌면 전부 다시 자름
    return data.get("files", {})


def _save_crop_cache(cropped_root: Path, threshold: int, padding: int, files: dict) -> None:
    try:
        (cropped_root / CROP_CACHE_NAME).write_text(
            json.dumps({"v": CROP_CACHE_VERSION, "threshold": threshold, "padding": padding, "files": files}),
            encoding="utf-8")
    except OSError as exc:
        print(f"  (자르기 기록 저장 실패 — 다음 실행 때 전부 다시 자름: {exc})")


def _list_images(image_root: Path) -> list[Path]:
    """확장자 순서(png → jpg → …)대로 — v0.7의 확장자별 rglob과 같은 순서. 하위 폴더 안의 이미지만 (바로 아래 파일은 제외)"""
    order = {ext: i for i, ext in enumerate(ALLOWED_EXTENSIONS)}
    files = [f for f in walk_files(image_root) if f.suffix.lower() in order and f.parent != image_root]
    return sorted(files, key=lambda f: order[f.suffix.lower()])


def crop_images(image_root: Path, cropped_root: Path, threshold: int, padding: int, cancel_check=None,
                thumb_width_px: int | None = THUMB_WIDTH_PX, log=print, tick=None) -> list[dict]:
    """v0.8: 결과 폴더를 지우지 않고, 원본(크기·수정 시각)과 설정이 같은 이미지는 이전 결과를 그대로 씀.
    엑셀용 축소 이미지도 여기서(여러 스레드로) 미리 만듦.
    v0.8.1: 복사본을 만들지 않고 원본 폴더에서 바로 읽음 (원본은 읽기만 함)"""
    a, b = image_root.resolve(), cropped_root.resolve()
    if a == b or a in b.parents or b in a.parents:
        raise ValueError(f"결과 폴더가 원본 이미지 폴더와 겹칩니다: {cropped_root}")
    image_files = _list_images(image_root)
    total = len(image_files)
    if not total:                                 # 이전 결과를 지우기 전에 멈춤
        raise ValueError(f"이미지가 든 Lot ID 폴더가 없습니다. 한 단계 위·아래 폴더인지 확인하세요: {image_root}")
    cropped_root.mkdir(parents=True, exist_ok=True)
    cache = _load_crop_cache(cropped_root, threshold, padding)
    log(f"이미지 자르는 중... (대상 {total:,}장)")

    # 이번 대상이 아닌 이전 결과 이미지는 정리 (crop_report.xlsx·기록 파일은 둠)
    wanted = {str(f.relative_to(image_root)) for f in image_files}
    for f in list(walk_files(cropped_root)):
        if f.suffix.lower() in ALLOWED_EXTENSIONS and str(f.relative_to(cropped_root)) not in wanted:
            f.unlink()
    for dirpath, dirnames, filenames in os.walk(cropped_root, topdown=False):   # 비게 된 폴더 정리
        if Path(dirpath) != cropped_root and not os.listdir(dirpath):
            os.rmdir(dirpath)

    results: list[dict | None] = [None] * total
    new_cache: dict = {}
    lock = threading.Lock()
    processed_count = 0
    reused = 0

    def process_one(i: int, src: Path):
        nonlocal processed_count, reused
        if cancel_check and cancel_check(): return

        rel = str(src.relative_to(image_root))
        dst = cropped_root / rel
        lot_id, kind = parse_lot_kind(src.stem)
        rec = None
        try:
            st = src.stat()
            sig = [st.st_size, st.st_mtime_ns]
            old = cache.get(rel)
            if old and old.get("sig") == sig and old.get("dst_size") == (dst.stat().st_size if dst.exists() else -1):
                rec = {"lot_id": lot_id, "kind": kind, "src": src, "dst": dst,
                       "bbox": tuple(old["bbox"]), "status": old["status"]}
                with lock:
                    reused += 1
            else:
                dst.parent.mkdir(parents=True, exist_ok=True)
                with Image.open(src) as img:
                    bbox = find_non_black_bbox(img, threshold=threshold)
                    if bbox is None:
                        status = "NO_OBJECT_DETECTED"
                        used_bbox = (0, 0, img.width, img.height)
                        cropped = img.copy()
                    else:
                        status = "OK"
                        x_min, y_min, x_max, y_max = bbox
                        used_bbox = (max(0, x_min-padding), max(0, y_min-padding), min(img.width, x_max+padding), min(img.height, y_max+padding))
                        cropped = img.crop(used_bbox)

                    if dst.suffix.lower() in (".jpg", ".jpeg") and cropped.mode not in ("RGB", "L"):
                        cropped = cropped.convert("RGB")
                    cropped.save(dst)
                rec = {"lot_id": lot_id, "kind": kind, "src": src, "dst": dst, "bbox": used_bbox, "status": status}
            if thumb_width_px and kind in ("BU", "WU"):
                rec["thumb"] = resized_png_bytes(dst, thumb_width_px)
            with lock:
                new_cache[rel] = {"sig": sig, "bbox": list(rec["bbox"]), "status": rec["status"],
                                  "dst_size": dst.stat().st_size}
        except Exception as exc:
            rec = {"lot_id": lot_id, "kind": kind, "src": src, "dst": None, "bbox": None, "status": f"ERROR: {exc}"}
        results[i] = rec

        with lock:
            processed_count += 1
            if processed_count == 1 or processed_count % 20 == 0 or processed_count == total:
                tick_if(tick, processed_count, total)

    max_workers = min(32, (os.cpu_count() or 4) + 4)
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        list(executor.map(process_one, range(total), image_files))

    _save_crop_cache(cropped_root, threshold, padding, new_cache)
    if reused:
        log(f"   이전 결과 재사용 {reused:,}개 · 새로 자름 {total - reused:,}개")
    failed = [r for r in results if r is not None and r["status"].startswith("ERROR")]
    if failed:
        log(f"   ⚠ 자르지 못한 이미지 {len(failed):,}장 (예: {failed[0]['src'].name} — {failed[0]['status']})")
    return [r for r in results if r is not None]

def _add_extra_sheets(wb, latest: dict, grouped: dict, found: dict, make_image, log) -> None:
    """v0.9.1: NG 시트(맨 앞) · 누락 시트(맨 뒤). 실패해도 결과 시트는 저장"""
    try:
        import bu_extra_sheets as extra
        keys = {lot: normalize_lot_id(m["lot_id"]) if m else "" for lot, m in found.items()}
        missing = extra.find_missing(latest, grouped, keys)
        if latest:
            ng = extra.find_ng(latest, excel_measurement_value, BU_SPEC_MIN, WU_SPEC_MIN)
            extra.add_ng_sheet(wb, ng, {k: grouped[lot] for lot, k in keys.items() if k}, make_image)
            log("   " + extra.ng_summary(ng))
        extra.add_missing_sheet(wb, missing)
        log("   " + extra.missing_summary(missing))
    except Exception as exc:
        log(f"   ⚠ NG·누락 시트를 만들지 못했습니다: {exc}")


def write_excel(records, excel_path: Path, latest_measurements=None, image_width_px: int = THUMB_WIDTH_PX, cancel_check=None,
                extra=None, log=print, tick=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "결과"
    ws.append(["LotID", "판정", "BU data 수치화", "BU Image", "WU data", "WU Image"])

    latest = latest_measurements or {}
    grouped = {}
    thumbs = {str(rec["dst"]): rec.get("thumb") for rec in records if rec.get("dst") is not None}
    for rec in records:
        lot_id, kind = rec["lot_id"], rec["kind"]
        grouped.setdefault(lot_id, {"BU": None, "WU": None})
        if kind in ("BU", "WU") and rec["dst"] and not grouped[lot_id][kind]:
            grouped[lot_id][kind] = rec["dst"]

    def make_image(img_path):
        if not img_path or not Path(img_path).exists():
            return None
        pre = thumbs.get(str(img_path)) if image_width_px == THUMB_WIDTH_PX else None
        return xl_image_from_bytes(pre) if pre else get_resized_xl_image(Path(img_path), image_width_px)

    found = {lot_id: find_measurement(lot_id, latest) for lot_id in grouped}
    row_idx = 2
    for lot_id in sorted(grouped.keys()):
        ensure_not_cancelled(cancel_check)
        ws.cell(row=row_idx, column=1, value=lot_id)
        m = found[lot_id]
        ws.cell(row=row_idx, column=2, value=m.get("judge", ""))
        ws.cell(row=row_idx, column=3, value=excel_measurement_value(m.get("black_uniformity", "")))
        ws.cell(row=row_idx, column=5, value=excel_measurement_value(m.get("white_uniformity", "")))

        max_h = 0
        for col, kind in [("D", "BU"), ("F", "WU")]:
            xl_img = make_image(grouped[lot_id][kind])
            if xl_img:
                ws.add_image(xl_img, f"{col}{row_idx}")
                max_h = max(max_h, xl_img.height)

        ws.row_dimensions[row_idx].height = max(25, int(max_h * 0.75))
        row_idx += 1

    # 조건부 서식
    last_row = max(2, row_idx - 1)
    green_fill = PatternFill("solid", fgColor="D1FAE5")
    red_fill = PatternFill("solid", fgColor="FEE2E2")
    yellow_fill = PatternFill("solid", fgColor="FEF3C7")
    
    ws.conditional_formatting.add(f"B2:B{last_row}", FormulaRule(formula=['B2="OK"'], fill=green_fill))
    ws.conditional_formatting.add(f"B2:B{last_row}", FormulaRule(formula=['B2="NG"'], fill=red_fill))
    ws.conditional_formatting.add(f"C2:C{last_row}", CellIsRule(operator="lessThan", formula=[str(BU_SPEC_MIN)], fill=yellow_fill))
    ws.conditional_formatting.add(f"E2:E{last_row}", CellIsRule(operator="lessThan", formula=[str(WU_SPEC_MIN)], fill=yellow_fill))

    # 컬럼 너비
    for col, width in zip("ABCDEF", [26, 12, 14, 36, 14, 36]):
        ws.column_dimensions[col].width = width

    if extra is not None:                      # v0.6: 공정능력 시트 (실패해도 결과 시트는 저장)
        try:
            extra(wb)
        except Exception as exc:
            log(f"   ⚠ 공정능력 시트를 만들지 못했습니다: {exc}")

    _add_extra_sheets(wb, latest, grouped, found, make_image, log)
    log("엑셀 저장 중...")
    tick_if(tick, 1, 1)
    wb.save(excel_path)
    return wb.sheetnames

def capability_sheet_writer(latest_measurements: dict, records: list, log=print):
    """(4번 ②안) 판정 = 이번 실행에서 고른 측정 CSV 전체(LotID별 최신), 이미지 정리본 LotID는 참고로 표시"""
    def add(wb):
        try:                                    # 무거운 모듈은 시트를 만들 때만 불러옴 (실행 시작 속도 유지)
            import pandas as pd
            import capability_sheet
            from capability import is_constant
        except ImportError as exc:
            log(f"   ⚠ 공정능력 시트 생략 (필요한 모듈 없음: {exc})")
            return
        if not latest_measurements:
            log("   ⚠ 공정능력 시트 생략 (측정 CSV 없음)")
            return
        rows = []
        for key, m in latest_measurements.items():
            bu, wu = excel_measurement_value(m.get("black_uniformity")), excel_measurement_value(m.get("white_uniformity"))
            rows.append({"key": key, "LotID": m.get("lot_id", key), "time": m.get("time_raw"), "model": m.get("model_name", ""),
                         "BU": bu if isinstance(bu, float) else np.nan, "WU": wu if isinstance(wu, float) else np.nan})
        full = pd.DataFrame(rows)
        image_lots = {rec["lot_id"] for rec in records if rec.get("dst")}
        sub_keys = set()
        for lot in image_lots:
            m = find_measurement(lot, latest_measurements)
            if m:
                sub_keys.add(normalize_lot_id(m["lot_id"]))
        sub_mask = full["key"].isin(sub_keys)
        bu_vals = full["BU"].dropna()
        ld = bool(len(bu_vals) > 1 and is_constant(bu_vals))
        models = [str(x) for x in full["model"] if str(x or "").strip()]
        model = max(set(models), key=models.count) if models else ""
        if not model:
            codes = [re.search(r"V[A-Z]{2}\d{3}[A-Z]{4}\d{2}", str(x)) for x in full["LotID"]]
            codes = [c.group(0) for c in codes if c]
            model = max(set(codes), key=codes.count) if codes else ""
        files = {m.get("source_file") for m in latest_measurements.values()}
        caps = capability_sheet.write_compare_sheet(
            wb, full[["LotID", "WU", "BU", "time"]], sub_mask, ld,
            {"model": model, "csv_files": len(files), "version": f"Tool B {TOOL_VERSION}"})
        log(f"공정능력 계산 중... (측정 전체 n = {len(full)} · 이미지 정리본 n = {int(sub_mask.sum())})" + (" · LD 모델: BU 제외" if ld else ""))
        for name in ("WU", "BU"):
            a, b = caps[name]
            if a.ld:
                log(f"   {name}   N/A (LD 모델)")
            elif a.n >= 2:
                txt = f"   {name}   Cp {a.cp:.2f} / Cpk {a.cpk:.2f}   [{a.verdict}]"
                if b.n >= 2:
                    txt += f" · 정리본 Cp {b.cp:.2f} / Cpk {b.cpk:.2f}"
                log(txt)
    return add


def report_path(save_dir: Path, now: datetime) -> Path:
    """결과 엑셀 경로: BU_Image 정리_날짜_시간.xlsx (같은 초에 또 만들면 뒤에 번호)"""
    base = f"{RESULT_PREFIX}{now:%Y%m%d_%H%M%S}"
    path, n = save_dir / f"{base}.xlsx", 2
    while path.exists():
        path, n = save_dir / f"{base}_{n}.xlsx", n + 1
    return path


def _stage(progress, lo: int, hi: int, name: str):
    """한 단계의 n/N 진행을 전체 진행률(%)로 바꿔 알림"""
    def tick(cur: int, total: int):
        progress(lo + (hi - lo) * cur / total, f"{name} {cur:,}/{total:,}" if total > 1 else name)
    return tick if progress else None


def run_pipeline(integrated_root: Path, data_root: Path, threshold: int, padding: int, cancel_check=None,
                 make_capability: bool = True, save_dir: Path | None = None, log=print, progress=None, csv_files=None) -> dict:
    """save_dir: 결과 엑셀을 넣을 폴더 (기본 = BU Image의 상위 날짜 폴더). progress(퍼센트, 단계 글자).
    csv_files: 측정 CSV를 직접 정할 때 (없으면 data_root에서 찾음)"""
    cropped_root = cropped_folder(integrated_root)
    ensure_not_cancelled(cancel_check)
    folders, _ = collect_latest_lotid_folders(integrated_root, cancel_check, log, _stage(progress, 0, 10, "이미지 폴더 확인"))
    if not folders:
        raise ValueError(f"이미지 폴더 안에 하위 폴더가 없습니다. 한 단계 위·아래 폴더인지 확인하세요: {integrated_root}")
    latest_m, _ = collect_latest_measurements(data_root, cancel_check, log, _stage(progress, 10, 25, "측정 CSV 읽기"), csv_files)
    records = crop_images(integrated_root, cropped_root, threshold, padding, cancel_check,
                          log=log, tick=_stage(progress, 25, 85, "이미지 자르기"))
    ensure_not_cancelled(cancel_check)
    extra = capability_sheet_writer(latest_m, records, log) if make_capability else None
    excel_path = report_path(Path(save_dir) if save_dir else integrated_root.parent, datetime.now())
    sheets = write_excel(records, excel_path, latest_m, cancel_check=cancel_check, extra=extra, log=log,
                         tick=_stage(progress, 85, 95, "엑셀 저장"))
    log(f"✅ 정리 완료: {excel_path.name}")
    for name in (n for n in sheets if n != "결과"):
        log(f"   └ 시트 추가: {name}")
    n_ok = sum(1 for r in records if r["status"] == "OK")
    log(f"   └ 잘린 이미지 {n_ok:,}장: {cropped_root.name}")
    if progress:
        progress(100, "완료")
    return {"excel_path": excel_path}


if __name__ == "__main__":
    print(f"\n--- BU Organize One Click {TOOL_VERSION} ---")
    ir = Path(input("1) 이미지 통합 폴더: ").strip())
    dr = Path(input("2) 측정 데이터 폴더: ").strip())
    th = int(input("3) 임계값 [12]: ") or 12)
    pd = int(input("4) 패딩 [20]: ") or 20)
    run_pipeline(ir, dr, th, pd)
