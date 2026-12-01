"""Tool A v1.7.0 시험: 짝 파일·저장 폴더 따라가기, EEPROM Hex, 양식 경로, 커서, 여러 날짜 연속 정리 (값·ID는 가상)
사용: python tests/test_oneclick_v17.py"""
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
import history_db  # noqa: E402
import oneclick_inputs as oi  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

TEMPLATE = ROOT / "OneClick" / "양식_Daily data_BU설비_광학데이터_날짜.xlsx"
TMP = Path(tempfile.mkdtemp())
HC = ("Time,Panel,Panel_ID,Judge,White_SX,White_SY,White_LV,Red_X,Red_Y,Green_X,Green_Y,Blue_X,Blue_Y,Black_LV,"
      "EEPROM_59,EEPROM_Verify")
HL = "Time,Panel,Panel_ID,Judge,Black_Uniformity,White_Uniformity"


def make_day(root, name, lmk=True, bu_const=False, eep=("06", "1B", "21", "1e", "00", "20")):
    d = root / name
    d.mkdir(parents=True, exist_ok=True)
    tag = name[-2:] if name[-2:].isdigit() else "01"
    ca, lm = [HC], [HL]
    for i, e in enumerate(eep):
        pid = f"XX-{i:03d}-VMA129BLAC012611{tag}A{i:05d}"
        ver = "NONE" if e == "00" else "OK"
        ca.append(f"2026.11.{tag} 09:{i:02d}:00,P1,{pid},OK,0.29,0.32,900.1,0.64,0.35,0.29,0.65,0.14,0.06,0.65,{e},{ver}")
        lm.append(f"2026.11.{tag} 09:{i:02d}:30,P1,{pid},OK,{0 if bu_const else 60 + i},{88 - i * .5 - int(tag) * .01}")
    (d / "LVDataLog.csv").write_text("\n".join(ca) + "\n", encoding="utf-8")
    if lmk:
        (d / "LMK6DataLog.csv").write_text("\n".join(lm) + "\n", encoding="utf-8")
    return d


def test_hex():
    for raw, exp in (("06", "06"), ("6", "06"), ("1e", "1E"), ("0x1B", "1B"), (" 21 ", "21"), ("00", "00")):
        assert oi.normalize_hex(raw) == exp, (raw, oi.normalize_hex(raw))
    for raw in ("ZZ", "OK", None):
        assert oi.normalize_hex(raw) == raw, "Hex가 아니면 값을 바꾸지 않음"


def test_pair_ignores_outputs():
    d = make_day(TMP / "pair", "17")
    for n in ("CA410_cleaned_20261201_111032.xlsx", "LMK6_cleaned_20261201_111032.xlsx", "~$LMK6_x.xlsx"):
        (d / n).write_bytes(b"x")
    assert oi.find_pair(str(d / "LVDataLog.csv"), "LMK6") == str(d / "LMK6DataLog.csv")
    assert oi.find_pair(str(d / "LMK6DataLog.csv"), "CA410") == str(d / "LVDataLog.csv")


def test_resolve_follows_day():
    r = TMP / "follow"
    d1, d2, d3 = make_day(r, "17"), make_day(r, "19"), make_day(r, "24", lmk=False)
    s0 = oi.empty_inputs()
    s1, _ = oi.select_input(s0, "CA410", str(d1 / "LVDataLog.csv"))
    s2, log2 = oi.select_input(s1, "CA410", str(d2 / "LVDataLog.csv"))
    assert s0 == oi.empty_inputs(), "원본 상태를 바꾸지 않음"
    assert Path(s2["LMK6"]) == d2 / "LMK6DataLog.csv" and Path(s2["save_dir"]) == d2
    text = "\n".join(log2)
    assert "LMK6" in text and "변경" in text and "저장 폴더" in text and str(d2) in text.replace("/", "\\"), text
    s3, log3 = oi.select_input(s2, "CA410", str(d3 / "LVDataLog.csv"))
    assert s3["LMK6"] == "", "짝이 없으면 다른 날짜 파일을 남기지 않음"
    assert "비웠습니다" in "\n".join(log3)
    s4, _ = oi.select_input(s3, "LMK6", str(d1 / "LMK6DataLog.csv"))
    assert Path(s4["CA410"]) == d1 / "LVDataLog.csv", "LMK6를 먼저 골라도 따라감"
    other = TMP / "manual"
    other.mkdir()
    (other / "LMK6DataLog.csv").write_text(HL + "\n")
    s5, log5 = oi.select_input(s3, "LMK6", str(other / "LMK6DataLog.csv"))
    assert Path(s5["CA410"]) == d3 / "LVDataLog.csv" and "다른 폴더" in "\n".join(log5), "직접 고른 파일은 남기고 알림"


def run_one(d, **kw):
    lines = []
    res = oc.process({"ca_path": str(d / "LVDataLog.csv"), "lmk_path": str(d / "LMK6DataLog.csv"),
                      "template_path": str(TEMPLATE), "save_dir": str(d), "make_individual": False, "make_cpk": False,
                      "ld": False, "append_db": True, "db_path": str(d / "DB.xlsx"), **kw}, lines.append)
    return res, "\n".join(lines)


def test_process_hex_and_db_log():
    d = make_day(TMP / "proc", "17")
    res, log = run_one(d)
    ws = load_workbook(res["out_path"]).worksheets[0]
    cells = [ws.cell(r, 27) for r in range(20, 26)]
    assert [c.value for c in cells] == ["06", "1B", "21", "1E", "00", "20"], [c.value for c in cells]
    assert all(isinstance(c.value, str) and c.number_format == "@" for c in cells), "엑셀에서 글자(Hex) 서식"
    data, _ = history_db.load(d / "DB.xlsx")
    assert data["EEPROM_값"].tolist() == ["06", "1B", "21", "1E", "00", "20"]
    assert "EEPROM 번지 59" in log and "Verify" in log and "1건" in log, log
    assert res["db"] == (6, 0) and "전체 6행" in log, log


def make_app(home):
    home.mkdir(parents=True, exist_ok=True)
    if not (home / oc.SETTINGS_NAME).exists():             # 실제 공용 DB를 건드리지 않게
        (home / oc.SETTINGS_NAME).write_text(json.dumps({"db_path": str(home / "DB.xlsx")}), encoding="utf-8")
    oc.app_base_dir = lambda: home
    root = tk.Tk()
    root.withdraw()
    return root, oc.OneClickApp(root)


def test_app_template_and_settings():
    home = TMP / "home"
    home.mkdir()
    (home / oc.SETTINGS_NAME).write_text(json.dumps(
        {"db_path": str(home / "DB.xlsx"), "template_path": str(TEMPLATE)}), encoding="utf-8")
    fixed, chosen = TMP / "fixed.xlsx", TMP / "chosen.xlsx"
    for f in (fixed, chosen):
        f.write_bytes(TEMPLATE.read_bytes())
    assert oc.DEFAULT_TEMPLATE_PATH == ("C:/Users/TOVIS/Desktop/업무/00. 곽원용/01. PJT/2025/3. 12.9 inch_VDA129BLAC01/"
                                        "0. 양산 대응 폴더/Daily data 정리/양식_Daily data_BU설비_광학데이터_날짜.xlsx")
    keep, oc.DEFAULT_TEMPLATE_PATH = oc.DEFAULT_TEMPLATE_PATH, str(fixed)
    root, app = make_app(home)
    assert app.ent_temp.get() == str(fixed), "예전에 저장된 임시 경로보다 정한 경로가 우선"
    oc.filedialog.askopenfilename = lambda **_k: str(chosen)
    app.browse_template()
    root.destroy()
    root, app = make_app(home)
    assert app.ent_temp.get() == str(chosen), "'변경'으로 직접 고른 양식은 유지"
    root.destroy()
    oc.DEFAULT_TEMPLATE_PATH = keep


def test_app_browse_and_ld_reset():
    r = TMP / "appdays"
    ld, normal = make_day(r, "17", bu_const=True), make_day(r, "19")
    root, app = make_app(TMP / "home2")
    for d in (ld, normal):
        oc.filedialog.askopenfilename = lambda _d=d, **_k: str(_d / "LVDataLog.csv")
        app.browse_file(app.ent_ca, "CA410")
        assert Path(app.ent_lmk.get()) == d / "LMK6DataLog.csv" and Path(app.ent_save.get()) == d
        assert app.var_ld.get() == (d is ld), "LD 자동 체크가 다음 날짜에 남지 않음"
    log = app.txt_log.get("1.0", "end")
    assert log.count("저장 폴더") >= 2 and "변경" in log, log
    root.destroy()


def test_caret_released():
    root, app = make_app(TMP / "home3")
    app.btn_batch.config(command="")                       # 시험 클릭으로 선택 창이 열리지 않게
    root.deiconify()
    root.update()
    for w in (app.btn_batch, app.ent_ca.master.master, app.txt_log.master.master):
        app.ent_save.focus_force()
        root.update()
        w.event_generate("<Button-1>", x=2, y=2)
        root.update()
        assert root.focus_get() is not app.ent_save, f"{w}: 다른 곳을 누르면 입력 칸 커서가 사라짐"
        w.event_generate("<ButtonRelease-1>", x=-50, y=-50)
        root.update()
    app.ent_save.event_generate("<Button-1>", x=5, y=5)
    root.update()
    assert root.focus_get() is app.ent_save, "입력 칸을 누르면 그대로 입력 가능"
    root.destroy()


def test_scan_and_batch():
    r = TMP / "월"
    a, b, c = make_day(r / "11월", "17"), make_day(r / "11월", "19"), make_day(r / "11월", "24", bu_const=True)
    make_day(r / "11월", "25", lmk=False)
    make_day(r / "11월" / "17", "BU Image")
    (r / "11월" / "빈폴더").mkdir()
    (c / "Daily data 통합정리_20261124.xlsx").write_bytes(b"x")
    for root_dir, prefix in ((r / "11월", ""), (r, "11월/")):
        days = oi.scan_days(root_dir)
        assert [x["name"] for x in days] == [prefix + n for n in ("17", "19", "24", "25")], [x["name"] for x in days]
    assert [x["ready"] for x in days] == [True, True, True, False]
    assert [x["done"] for x in days] == [False, False, True, False]
    (b / "LVDataLog.csv").write_text("Time,Panel\n2026.11.19 09:00:00,P1\n")      # 깨진 날짜
    db_path, notes, lines = TMP / "batchdb.xlsx", [], []
    opts = {"template_path": str(TEMPLATE), "make_individual": False, "make_cpk": False, "append_db": True,
            "db_path": str(db_path)}
    ready = [x for x in days if x["ready"]]
    res = oi.run_batch(ready, opts, oc.process, oc.detect_ld, lines.append,
                       on_day=lambda i, n, r_: notes.append((i, n, r_["name"], r_["ok"])))
    assert notes == [(1, 3, "11월/17", True), (2, 3, "11월/19", False), (3, 3, "11월/24", True)], notes
    assert [x["ld"] for x in res] == [False, False, True], "날짜마다 LD를 따로 판단"
    assert len(history_db.load(db_path)[0]) == 12, "실패한 날짜가 있어도 다음 날짜 계속"
    assert list(a.glob("Daily data 통합정리_*.xlsx")) and Path(res[2]["out"]).parent == c, "결과는 각 날짜 폴더"
    assert oi.run_batch(ready, opts, oc.process, oc.detect_ld, lines.append, stop=lambda: True) == []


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
