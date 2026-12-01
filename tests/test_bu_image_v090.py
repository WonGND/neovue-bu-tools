"""Tool B v0.9.0 시험: OneClick과 같은 화면 · 로그 · 저장 이름 · 날짜 따라가기 · 여러 날짜 연속 정리 (값·이미지는 가상)
사용: python tests/test_bu_image_v090.py"""
import hashlib
import json
import re
import sys
import tempfile
import time
import tkinter as tk
from pathlib import Path

sys.dont_write_bytecode = True
sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "BU_LotID"), str(ROOT / "common")]
import bu_image_inputs as bi  # noqa: E402
import BU_organize_gui_v05 as gui  # noqa: E402
import BU_organize_one_click_v05 as tb  # noqa: E402
import ui_style as ui  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from PIL import Image, ImageDraw  # noqa: E402

TMP = Path(tempfile.mkdtemp())
NAME_RE = re.compile(r"^BU_Image 정리_\d{8}_\d{6}\.xlsx$")
popups = []
for _n in ("showinfo", "showwarning", "showerror"):
    setattr(gui.messagebox, _n, lambda *a, **_k: popups.append(a))


def make_day(root, name, images=True, csv=True, lots=4):
    d = root / name
    d.mkdir(parents=True, exist_ok=True)
    rows = ["Time,Panel,Panel_ID,Judge,Black_Uniformity,White_Uniformity"]
    for i in range(lots):
        lot = f"XX-{i:03d}-VMA129BLAC01261117A{i:05d}"
        rows.append(f"2026.11.17 09:{i:02d}:00,P1,{lot},OK,{60 + i},{88 - i}")
        if images:
            folder = d / "BU Image" / ("Left" if i % 2 else "Right") / lot
            folder.mkdir(parents=True, exist_ok=True)
            for kind in ("BU", "WU"):
                im = Image.new("RGB", (80, 50), "black")
                ImageDraw.Draw(im).rectangle([20, 10, 60, 40], fill=(90 + i, 90, 90))
                im.save(folder / f"{lot}_{kind}_1.png")
    if csv:
        (d / "LMK6DataLog.csv").write_text("\n".join(rows) + "\n", encoding="utf-8")
    return d


def test_report_name_and_folder():
    d = make_day(TMP / "name", "17")
    lines, prog = [], []
    res = tb.run_pipeline(d / "BU Image", d, 12, 20, log=lines.append, progress=lambda p, t: prog.append((p, t)))
    x = Path(res["excel_path"])
    assert NAME_RE.match(x.name) and x.parent == d, x
    assert load_workbook(x).sheetnames == ["NG", "결과", "공정능력_BU_WU", "누락"]
    other = TMP / "name" / "other"
    other.mkdir()
    assert Path(tb.run_pipeline(d / "BU Image", d, 12, 20, save_dir=other, log=lines.append)["excel_path"]).parent == other
    pcts = [p for p, _ in prog]
    assert pcts == sorted(pcts) and pcts[-1] == 100 and any("자르기" in t for _, t in prog), prog
    text = "\n".join(lines)
    assert "진행:" not in text and "✅ 정리 완료: BU_Image 정리_" in text and "└ 시트 추가: 공정능력_BU_WU" in text, text


def test_same_second_does_not_overwrite():
    d = TMP / "dup"
    d.mkdir()
    now = tb.datetime(2026, 12, 1, 13, 0, 0)
    a = tb.report_path(d, now)
    assert a.name == "BU_Image 정리_20261201_130000.xlsx"
    a.write_bytes(b"x")
    assert tb.report_path(d, now) != a and not tb.report_path(d, now).exists()


def test_empty_folder_is_error():
    d = TMP / "empty" / "BU Image"
    d.mkdir(parents=True)
    try:
        tb.run_pipeline(d, d.parent, 12, 20, log=lambda *_: None)
    except ValueError as exc:
        assert "이미지" in str(exc)
    else:
        raise AssertionError("빈 폴더는 오류로 알려야 함")


def test_select_follows_day():
    r = TMP / "follow"
    d1, d2, d3 = make_day(r, "17"), make_day(r, "19"), make_day(r, "24", csv=False)
    s0 = bi.empty_inputs()
    s1, log1 = bi.select_image(s0, str(d1 / "BU Image"))
    assert s0 == bi.empty_inputs() and Path(s1["data"]) == d1 and Path(s1["save_dir"]) == d1
    assert "자동으로 설정" in "\n".join(log1)
    s2, log2 = bi.select_image(s1, str(d2 / "BU Image"))
    assert Path(s2["data"]) == d2 and Path(s2["save_dir"]) == d2, s2
    assert "변경" in "\n".join(log2) and "저장 폴더" in "\n".join(log2)
    s3, log3 = bi.select_image(s2, str(d3 / "BU Image"))
    assert s3["data"] == "" and "비웠습니다" in "\n".join(log3), "다른 날짜 측정 데이터를 남기지 않음"
    s4, _ = bi.select_data(s2, str(d1))
    assert Path(s4["image"]) == d1 / "BU Image" and Path(s4["save_dir"]) == d1, "측정 폴더를 먼저 골라도 따라감"
    s5, log5 = bi.select_image(s0, str(d1))
    assert Path(s5["image"]) == d1 / "BU Image" and "BU Image" in "\n".join(log5), "날짜 폴더를 골라도 BU Image를 찾음"
    mismatch = {**s2, "data": str(d1)}
    assert "다른" in bi.mismatch_note(mismatch) and bi.mismatch_note(s2) == ""


def test_scan_days():
    r = TMP / "scan"
    make_day(r / "11월", "17")
    make_day(r / "11월", "19", csv=False)
    make_day(r / "11월", "24", images=False)
    done = make_day(r / "11월", "26")
    (done / "BU_Image 정리_20261126_100000.xlsx").write_bytes(b"x")
    old = make_day(r / "11월", "06_T2")
    (old / "BU Image_LotID_latest_v1_cropped_v1").mkdir()
    (old / "BU Image_LotID_latest_v1_cropped_v1" / "crop_report.xlsx").write_bytes(b"x")
    for base, prefix in ((r / "11월", ""), (r, "11월/")):
        days = bi.scan_days(base)
        assert [x["name"] for x in days] == [prefix + n for n in ("06_T2", "17", "19", "26")], [x["name"] for x in days]
    assert [x["ready"] for x in days] == [True, True, False, True]
    assert [x["done"] for x in days] == [True, False, False, True], "예전 crop_report.xlsx도 정리됨으로 봄"


def make_app(tag, **settings):
    home = TMP / tag
    home.mkdir(exist_ok=True)
    (home / gui.SETTINGS_FILENAME).write_text(json.dumps(settings), encoding="utf-8")
    gui.app_base_dir = lambda: home
    popups.clear()
    root = tk.Tk()
    root.withdraw()
    return root, gui.BUImageApp(root), home


def pump(root, cond, sec=40):
    end = time.time() + sec
    while time.time() < end and not cond():
        root.update()
        time.sleep(.02)
    assert cond(), "시간 초과"


def test_app_same_layout_as_oneclick():
    root, app, _ = make_app("layout")
    root.update_idletasks()
    texts = []

    def walk(w):
        try:
            texts.append(str(w.cget("text")))
        except tk.TclError:
            pass
        for c in w.winfo_children():
            walk(c)
    walk(root)
    for t in ("① 입력 폴더", "② 분석 옵션", "③ 결과 · 처리 로그", "결과 파일 열기", "폴더 열기", "? 사용법", "저장 폴더"):
        assert t in texts, (t, texts)
    assert isinstance(app.btn_run, ui.ProgressButton)
    assert "Consolas" in str(app.txt_log.cget("font")) and app.txt_log.cget("bg") == ui.T["log_bg"]
    assert re.match(r"^\[\d\d:\d\d:\d\d\] 프로그램이 시작되었습니다", app.txt_log.get("1.0", "2.0"))
    root.destroy()


def test_app_settings_kept_and_mismatch_warned():
    r = TMP / "kept"
    d1, d2 = make_day(r, "19"), make_day(r, "24")
    root, app, home = make_app("kept_home", image_root=str(d2 / "BU Image"), data_root=str(d1), default_threshold=15,
                               default_padding=25, make_capability=False)
    assert app.ent_image.get() == str(d2 / "BU Image") and app.var_threshold.get() == "15" and app.var_padding.get() == "25"
    assert app.var_cpk.get() is False
    assert "다른" in app.txt_log.get("1.0", "end"), "시작할 때 날짜가 어긋나 있으면 알림"
    gui.filedialog.askdirectory = lambda **_k: str(d1 / "BU Image")
    app.browse_image()
    assert Path(app.ent_data.get()) == d1 and Path(app.ent_save.get()) == d1
    saved = json.loads((home / gui.SETTINGS_FILENAME).read_text(encoding="utf-8"))
    assert Path(saved["image_root"]) == d1 / "BU Image" and saved["default_threshold"] == 15
    root.destroy()


def test_app_run():
    d = make_day(TMP / "run", "17")
    before = {f: hashlib.md5(f.read_bytes()).hexdigest() for f in (d / "BU Image").rglob("*.png")}
    root, app, home = make_app("run_home", image_root=str(d / "BU Image"), data_root=str(d), save_dir=str(d))
    app.start_process()
    pump(root, lambda: not app.running)
    out = list(d.glob("BU_Image 정리_*.xlsx"))
    assert len(out) == 1 and out[0].name in app.result_var.get() and app.status.get() == "완료", (out, app.status.get())
    log = app.txt_log.get("1.0", "end")
    assert all(re.match(r"^\[\d\d:\d\d:\d\d\] ", ln) for ln in log.strip().splitlines()), log
    assert str(app.btn_open_f.cget("state")) == "normal" and not popups, popups
    assert (home / gui.LOG_FILENAME).exists()
    assert before == {f: hashlib.md5(f.read_bytes()).hexdigest() for f in (d / "BU Image").rglob("*.png")}, "원본은 그대로"
    root.destroy()


def test_app_input_errors():
    root, app, _ = make_app("bad_home")
    app.start_process()
    assert popups and not app.running
    d = make_day(TMP / "bad", "17")
    for ent, v in ((app.ent_image, d / "BU Image"), (app.ent_data, d), (app.ent_save, d)):
        app._set(ent, str(v))
    popups.clear()
    app.var_threshold.set("abc")
    app.start_process()
    assert popups and not app.running
    popups.clear()
    app.var_threshold.set("300")
    app.start_process()
    assert popups and not app.running, "밝기는 0~255"
    root.destroy()


def test_app_batch():
    r = TMP / "batch"
    a, b, c = make_day(r, "17"), make_day(r, "19"), make_day(r, "24")
    days = bi.scan_days(r)
    for f in (b / "BU Image").rglob("*.png"):
        f.unlink()
    root, app, _ = make_app("batch_home")
    app.run_days(days)
    pump(root, lambda: not app.running)
    log = app.txt_log.get("1.0", "end")
    assert len(list(a.glob("BU_Image 정리_*.xlsx"))) == 1 and len(list(c.glob("BU_Image 정리_*.xlsx"))) == 1, log
    assert not list(b.glob("BU_Image 정리_*.xlsx")) and "확인 필요" in log and log.count("🔔") == 3, log
    assert len(popups) == 1 and "19" in str(popups[0])
    root.destroy()


def test_app_stop():
    d = make_day(TMP / "stop", "17", lots=60)
    root, app, _ = make_app("stop_home", image_root=str(d / "BU Image"), data_root=str(d), save_dir=str(d))
    app.start_process()
    app.stop()
    pump(root, lambda: not app.running)
    assert not list(d.glob("BU_Image 정리_*.xlsx")) and "중지" in app.status.get(), app.status.get()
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
