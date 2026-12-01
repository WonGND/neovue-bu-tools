"""Tool A v1.7.3 · Tool B v0.9.1 시험: BU Image 함께 정리 · NG 시트 · 누락 시트 · 경로 뒷부분 표시 · 이미지 폴더 이름
사용: python tests/test_ideas.py (값·이미지는 가상)"""
import hashlib
import importlib.util
import json
import sys
import tempfile
import tkinter as tk
from pathlib import Path

sys.dont_write_bytecode = True
sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("oneclick", ROOT / "OneClick" / "One_click_정리.py")
oc = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oc)
import bu_image_inputs as bi  # noqa: E402
import BU_organize_gui_v05 as gui  # noqa: E402
import BU_organize_one_click_v05 as tb  # noqa: E402
import history_db  # noqa: E402
import oneclick_images as im  # noqa: E402
import oneclick_inputs as oi  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from PIL import Image, ImageDraw  # noqa: E402

TEMPLATE = ROOT / "OneClick" / "양식_Daily data_BU설비_광학데이터_날짜.xlsx"
TMP = Path(tempfile.mkdtemp())
GOOD = [(70, 90), (71, 91), (72, 92)]
CA = ("Time,Panel,Panel_ID,Judge,White_SX,White_SY,White_LV,Red_X,Red_Y,Green_X,Green_Y,Blue_X,Blue_Y,Black_LV,"
      "EEPROM_59,EEPROM_Verify")


def lot(i):
    return f"XX-{i:03d}-VMA129BLAC01261117A{i:05d}"


def make_day(root, name, values, no_image=(), only_bu=(), extra_image=(), images=True):
    """values = [(BU, WU), …] 측정값. no_image = 이미지 없는 번호, extra_image = 측정 없는 이미지 번호"""
    d = root / name
    d.mkdir(parents=True, exist_ok=True)
    lm, ca = ["Time,Panel,Panel_ID,Judge,Black_Uniformity,White_Uniformity"], [CA]
    for i, (bu, wu) in enumerate(values):
        day_no = name[:2] if name[:2].isdigit() else "17"
        lm.append(f"2026.11.{day_no} 09:{i:02d}:30,P1,{lot(i)},OK,{bu},{wu}")
        ca.append(f"2026.11.{day_no} 09:{i:02d}:00,P1,{lot(i)},OK,0.29,0.32,900,0.64,0.35,0.29,0.65,0.14,0.06,0.65,1B,OK")
    for i in [k for k in range(len(values)) if k not in no_image] + list(extra_image) if images else []:
        folder = d / "BU Image" / "Left" / lot(i)
        folder.mkdir(parents=True)
        for kind in ("BU",) if i in only_bu else ("BU", "WU"):
            pic = Image.new("RGB", (80, 50), "black")
            ImageDraw.Draw(pic).rectangle([20, 10, 60, 40], fill=(90 + i, 90, 90))
            pic.save(folder / f"{lot(i)}_{kind}_1.png")
    (d / "LMK6DataLog.csv").write_text("\n".join(lm) + "\n", encoding="utf-8")
    (d / "LVDataLog.csv").write_text("\n".join(ca) + "\n", encoding="utf-8")
    return d


def report(d, **kw):
    lines = []
    res = tb.run_pipeline(d / "BU Image", d, 12, 20, log=lines.append, **kw)
    return load_workbook(res["excel_path"]), "\n".join(lines)


# ------------------------------------------------------------------ 2. NG 시트
def test_ng_sheet():
    d = make_day(TMP / "ng", "17", GOOD + [(49.9, 90), (70, 79.9), (30, 60), (70, -100), (50, 80)], no_image=(5,))
    wb, log = report(d)
    assert wb.sheetnames == ["NG", "결과", "공정능력_BU_WU", "누락"], wb.sheetnames
    assert wb.active.title == "NG" and [s.title for s in wb if s.sheet_view.tabSelected] == ["NG"], "열면 NG부터, 시트 묶음 선택 없음"
    ws = wb["NG"]
    rows = {r[0].value: [c.value for c in r] for r in ws.iter_rows(min_row=2) if r[0].value}
    norm = {tb.normalize_lot_id(k): v for k, v in rows.items()}
    assert set(norm) == {tb.normalize_lot_id(lot(i)) for i in (3, 4, 5, 6)}, "경계값(BU 50 · WU 80)은 NG 아님"
    get = lambda i: norm[tb.normalize_lot_id(lot(i))]
    assert "BU" in get(3)[1] and "WU" not in get(3)[1] and "WU" in get(4)[1]
    assert "BU" in get(5)[1] and "WU" in get(5)[1], "둘 다 미달이면 사유 둘 다"
    assert "-100" in get(6)[1] and "측정" in get(6)[1], "WU -100은 측정 이상으로 구분"
    assert len(ws._images) == 6, "이미지 있는 NG 3개 × BU·WU"
    assert "NG" in log and "4개" in log, log
    assert len(wb["결과"]._images) == 14, "결과 시트는 그대로"


def test_ng_sheet_empty_and_ld():
    wb, _ = report(make_day(TMP / "ok", "17", GOOD))
    assert "없음" in str(wb["NG"]["A2"].value), wb["NG"]["A2"].value
    wb, _ = report(make_day(TMP / "ld", "17", [(0, 90), (0, 70), (0, 91)]))
    ids = [r[0].value for r in wb["NG"].iter_rows(min_row=2) if r[0].value]
    assert len(ids) == 1, "LD 모델은 BU로 NG 판정하지 않음"


def test_no_csv_has_no_ng_sheet():
    d = make_day(TMP / "nocsv", "17", GOOD)
    (d / "LMK6DataLog.csv").unlink()
    wb, _ = report(d)
    assert "NG" not in wb.sheetnames and "누락" in wb.sheetnames


# ------------------------------------------------------------------ 3. 누락 시트
def test_missing_sheet():
    d = make_day(TMP / "miss", "17", GOOD + [(70, 90)], no_image=(1,), only_bu=(2,), extra_image=(90,))
    wb, log = report(d)
    rows = [[c.value for c in r] for r in wb["누락"].iter_rows(min_row=2) if r[0].value]
    got = {(tb.normalize_lot_id(r[0]), r[1]) for r in rows}
    n = tb.normalize_lot_id
    assert got == {(n(lot(1)), "이미지 없음"), (n(lot(2)), "WU 이미지 없음"), (n(lot(90)), "측정값 없음")}, got
    assert "누락" in log and "3" in log
    wb, _ = report(make_day(TMP / "nomiss", "17", GOOD))
    assert "없음" in str(wb["누락"]["A2"].value)


# ------------------------------------------------------------------ 5. 이미지 폴더 이름
def test_crop_folder_name():
    d = make_day(TMP / "folder", "17", GOOD)
    report(d)
    assert (d / "BU_Image 정리_이미지" / "Left").is_dir() and not (d / "BU Image_LotID_latest_v1_cropped_v1").exists()
    assert tb.cropped_folder(d / "BU Image").name == "BU_Image 정리_이미지"
    assert tb.cropped_folder(d / "Left") != tb.cropped_folder(d / "Right"), "다른 이름 폴더끼리 결과가 섞이지 않음"
    assert tb.is_output_dir("BU_Image 정리_이미지") and tb.is_output_dir("BU Image_LotID_latest_v1_cropped_v1")
    old = d / "BU Image_LotID_latest_v1_cropped_v1"
    old.mkdir()
    (old / "keep.png").write_bytes(b"x")
    report(d)
    assert (old / "keep.png").exists(), "예전 폴더는 지우지 않음"
    assert [x["name"] for x in bi.scan_days(d.parent)] == ["17"] and bi.scan_days(d.parent)[0]["done"]


# ------------------------------------------------------------------ 1. OneClick에서 BU Image 함께 정리
def opts(d, **kw):
    return {"ca_path": str(d / "LVDataLog.csv"), "lmk_path": str(d / "LMK6DataLog.csv"), "template_path": str(TEMPLATE),
            "save_dir": str(d), "make_individual": False, "make_cpk": True, "ld": False, "append_db": True,
            "db_path": str(d / "DB.xlsx"), "make_images": True, **kw}


def run_both(o):
    lines, prog = [], []
    res = im.with_images(oc.process)(o, lines.append, lambda p, t: prog.append((p, t)))
    return res, "\n".join(lines), prog


def test_process_with_images():
    d = make_day(TMP / "both", "17", GOOD + [(40, 90)])
    before = {f: hashlib.md5(f.read_bytes()).hexdigest() for f in (d / "BU Image").rglob("*.png")}
    res, log, prog = run_both(opts(d))
    assert len(list(d.glob("Daily data 통합정리_*.xlsx"))) == 1 and len(list(d.glob("BU_Image 정리_*.xlsx"))) == 1
    assert Path(res["image_out"]).parent == d and not res["image_error"] and res["db"] == (4, 0)
    pcts = [p for p, _ in prog]
    assert pcts == sorted(pcts) and pcts[-1] == 100 and any("이미지" in t for _, t in prog), prog
    assert "✅ 통합 완료" in log and "✅ 정리 완료: BU_Image 정리_" in log
    assert before == {f: hashlib.md5(f.read_bytes()).hexdigest() for f in (d / "BU Image").rglob("*.png")}


def test_images_off_or_absent():
    d = make_day(TMP / "off", "17", GOOD)
    res, _, _ = run_both(opts(d, make_images=False))
    assert not list(d.glob("BU_Image 정리_*")) and res["out_path"]
    d = make_day(TMP / "absent", "17", GOOD, images=False)
    res, log, prog = run_both(opts(d))
    assert res["out_path"] and not res["image_error"] and "BU Image 폴더가 없어" in log and prog[-1][0] == 100


def test_image_failure_keeps_data_result():
    d = make_day(TMP / "fail", "17", GOOD)
    for f in (d / "BU Image").rglob("*.png"):
        f.unlink()
    res, log, _ = run_both(opts(d))
    assert res["out_path"] and res["db"] == (3, 0) and res["image_error"], "이미지가 실패해도 데이터 정리는 남음"
    assert "❌" in log


def test_uses_selected_lmk_file():
    d = make_day(TMP / "named", "17", GOOD)
    (d / "LMK6DataLog.csv").rename(d / "LMK6DataLog_261117.csv")
    res, log, _ = run_both(opts(d, lmk_path=str(d / "LMK6DataLog_261117.csv")))
    assert not res["image_error"] and "Lot ID 3개" in log, "이름이 다른 LMK6도 고른 파일을 그대로 씀"


def test_batch_with_images():
    r = TMP / "batch"
    a, b = make_day(r, "17", GOOD), make_day(r, "19", [(60, 85), (61, 86), (62, 87)])
    for f in (b / "BU Image").rglob("*.png"):
        f.unlink()
    db = TMP / "batch.xlsx"
    o = {k: v for k, v in opts(a).items() if k not in ("ca_path", "lmk_path", "save_dir", "ld")} | {"db_path": str(db)}
    res = oi.run_batch(oi.scan_days(r), o, im.with_images(oc.process), oc.detect_ld, lambda *_: None)
    assert [x["ok"] for x in res] == [True, False] and "BU Image" in res[1]["error"], res
    assert len(history_db.load(db)[0]) == 6 and list(a.glob("BU_Image 정리_*.xlsx"))
    notes = {x["name"]: x["note"] for x in oi.scan_days(r)}
    assert notes["17"] == "" and "BU Image" in notes["19"], "이미지를 아직 안 한 날짜 표시"


def make_app(home):
    home.mkdir(parents=True, exist_ok=True)
    if not (home / oc.SETTINGS_NAME).exists():
        (home / oc.SETTINGS_NAME).write_text(json.dumps({"db_path": str(home / "DB.xlsx")}), encoding="utf-8")
    oc.app_base_dir = lambda: home
    root = tk.Tk()
    return root, oc.OneClickApp(root)


def test_app_option_remembered():
    root, app = make_app(TMP / "home")
    assert app.var_images.get() is True
    app.var_images.set(False)
    app._save_settings()
    root.destroy()
    root, app = make_app(TMP / "home")
    assert app.var_images.get() is False
    root.destroy()


# ------------------------------------------------------------------ 4. 경로 뒷부분부터 표시
def test_path_tail_visible():
    long = "C:/" + "/".join(["아주 긴 폴더 이름 0123456789"] * 12) + "/11월/24"
    home = TMP / "tail"
    home.mkdir()
    (home / oc.SETTINGS_NAME).write_text(json.dumps({"db_path": str(home / "DB.xlsx"), "save_dir": long}), encoding="utf-8")
    root, app = make_app(home)
    root.update()
    assert app.ent_save.xview()[1] == 1.0, "처음 열 때"
    app._set(app.ent_ca, long + "/LVDataLog.csv")
    root.update()
    assert app.ent_ca.xview()[1] == 1.0, "새로 골랐을 때"
    root.geometry("760x600")
    root.update()
    assert app.ent_ca.xview()[1] == 1.0, "창 크기를 바꿨을 때"
    root.destroy()
    (home / gui.SETTINGS_FILENAME).write_text(json.dumps({"image_root": long, "data_root": long, "save_dir": long}), encoding="utf-8")
    gui.app_base_dir = lambda: home
    root = tk.Tk()
    app = gui.BUImageApp(root)
    root.update()
    assert all(e.xview()[1] == 1.0 for e in (app.ent_image, app.ent_data, app.ent_save))
    root.destroy()


if __name__ == "__main__":
    bad = 0
    for name, fn in [(k, v) for k, v in list(globals().items()) if k.startswith("test_")]:
        try:
            fn()
            print("OK  ", name, flush=True)
        except Exception as exc:
            bad += 1
            print("FAIL", name, type(exc).__name__, exc, flush=True)
    sys.exit(1 if bad else 0)
