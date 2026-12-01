"""OneClick에서 BU Image도 함께 정리 (Tool B의 처리 로직을 그대로 사용)"""
from __future__ import annotations

import os
from pathlib import Path

IMAGE_DIR = "BU Image"
DATA_SHARE = 45                           # 전체 진행률 중 데이터 정리가 차지하는 %


def _run_images(opts: dict, image_dir: Path, log, progress) -> str:
    """BU Image를 정리하고 결과 엑셀 경로를 돌려줌"""
    from BU_organize_one_click_v05 import DEFAULT_PADDING, DEFAULT_THRESHOLD, run_pipeline   # 쓸 때만 불러옴 (시작 속도)
    lmk = Path(opts["lmk_path"])
    csv_files = [lmk] if lmk.suffix.lower() == ".csv" else None      # 고른 LMK6 파일을 그대로 씀
    res = run_pipeline(image_dir, image_dir.parent, DEFAULT_THRESHOLD, DEFAULT_PADDING, csv_files=csv_files,
                       make_capability=bool(opts.get("make_cpk")), save_dir=Path(opts["save_dir"]), log=log, progress=progress)
    return str(res["excel_path"])


def with_images(process):
    """process(opts, log, progress)를 감싸 opts['make_images']면 BU Image까지 정리.
    이미지 정리가 실패해도 데이터 정리 결과는 그대로 두고 image_error로 알림"""
    def run(opts: dict, log=print, progress=None) -> dict:
        result = {"image_out": None, "image_error": ""}
        lmk = opts.get("lmk_path") or ""
        image_dir = Path(os.path.dirname(lmk)) / IMAGE_DIR if lmk else None
        wanted = bool(opts.get("make_images")) and image_dir is not None
        if not wanted or not image_dir.is_dir():
            result = {**process(opts, log, progress), **result}
            if wanted:
                log(f"{IMAGE_DIR} 폴더가 없어 이미지 정리는 건너뜁니다: {image_dir}")
            return result

        def part(lo, hi):
            return (lambda p, t: progress(lo + (hi - lo) * p / 100, t)) if progress else None
        result = {**process(opts, log, part(0, DATA_SHARE)), **result}
        try:
            log(f"{IMAGE_DIR}도 함께 정리합니다: {image_dir}")
            result = {**result, "image_out": _run_images(opts, image_dir, log, part(DATA_SHARE, 100))}
        except Exception as exc:
            log(f"❌ {IMAGE_DIR} 정리 실패: {exc}")
            result = {**result, "image_error": f"{IMAGE_DIR} 정리 실패: {exc}"}
        if progress:
            progress(100, "완료")
        return result
    return run
