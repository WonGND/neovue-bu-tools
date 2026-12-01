"""Tool A v1.7.2 시험: EEPROM 번지표를 툴 안에서 추가·수정·삭제 (값·ID는 가상)
사용: python tests/test_eeprom_dialog.py"""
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
import eeprom as ee  # noqa: E402
import eeprom_dialog as ed  # noqa: E402
import ui_style as ui  # noqa: E402

TMP = Path(tempfile.mkdtemp())
VMA, NEW = "VMA129BLAC01", "VXA123ABCD01"
popups = []
for _n in ("showinfo", "showwarning", "showerror"):
    setattr(ed.messagebox, _n, lambda *a, **_k: popups.append(a))


def make_file(code=NEW, cols=("EEPROM_12", "EEPROM_37", "EEPROM_Verify")):
    p = Path(tempfile.mkdtemp(dir=TMP)) / "LVDataLog.csv"
    p.write_text("Time,Panel_ID," + ",".join(cols) + "\n" + "\n".join(
        f"2026.11.17 09:00:0{i},XX-{i}-{code}261117A0000{i}," + ",".join("1B" for _ in cols) for i in range(3)) + "\n")
    return p


def test_save_table():
    p = TMP / "t.json"
    table = {VMA: {"address": 59, "format": "auto"}, NEW: {"address": 12, "format": "dec"}}
    ee.save_table(p, table)
    assert ee.load_table(p) == table
    before = p.read_text(encoding="utf-8")
    try:
        ee.save_table(p, {NEW: {"address": -1, "format": "auto"}})
    except ValueError:
        pass
    else:
        raise AssertionError("잘못된 번지를 저장함")
    assert p.read_text(encoding="utf-8") == before, "잘못된 값이면 파일을 바꾸지 않음"


def test_file_info():
    info = ee.file_info(str(make_file()))
    assert info == {"codes": [NEW], "addresses": [12, 37]}, info
    assert ee.file_info(str(TMP / "none.csv")) == {"codes": [], "addresses": []}
    assert ee.missing_models(info, {VMA: {"address": 59, "format": "auto"}}) == [NEW]
    assert ee.missing_models({"codes": [NEW], "addresses": []}, {}) == [], "EEPROM 열이 없는 파일은 물어보지 않음"


def dialog(table=None, info=None):
    root = tk.Tk()
    root.withdraw()
    ui.setup_style(root)
    p = Path(tempfile.mkdtemp(dir=TMP)) / ee.TABLE_NAME
    ee.save_table(p, table or {VMA: {"address": 59, "format": "auto"}})
    popups.clear()
    return root, ed.EepromDialog(root, p, info or {"codes": [], "addresses": []}), p


def test_dialog_add_edit_delete():
    root, d, p = dialog()
    d.var_code.set(" vxa123abcd01 ")
    d.var_addr.set("12")
    d.var_fmt.set(ed.FORMAT_LABELS["dec"])
    d.apply_row()
    assert d.table[NEW] == {"address": 12, "format": "dec"} and VMA in d.table, d.table
    assert ee.load_table(p).keys() == {VMA}, "저장을 누르기 전에는 파일을 바꾸지 않음"
    d.select(VMA)
    assert d.var_addr.get() == "59" and d.var_fmt.get() == ed.FORMAT_LABELS["auto"]
    d.var_addr.set("61")
    d.apply_row()
    d.save()
    assert d.saved and ee.load_table(p) == {VMA: {"address": 61, "format": "auto"}, NEW: {"address": 12, "format": "dec"}}
    root.destroy()
    root, d, p = dialog({VMA: {"address": 59, "format": "auto"}, NEW: {"address": 12, "format": "dec"}})
    d.select(NEW)
    d.delete_row()
    d.save()
    assert ee.load_table(p) == {VMA: {"address": 59, "format": "auto"}}
    root.destroy()


def test_dialog_rejects_bad_input():
    root, d, _p = dialog()
    for code, addr in (("", "12"), (NEW, ""), (NEW, "abc"), (NEW, "-1"), ("ABC", "12"), (NEW, "256")):
        popups.clear()
        d.var_code.set(code)
        d.var_addr.set(addr)
        d.apply_row()
        assert popups and d.table.keys() == {VMA}, (code, addr, d.table)
    root.destroy()


def test_dialog_save_applies_typed_row():
    root, d, p = dialog()
    d.var_code.set(NEW)
    d.var_addr.set("12")
    d.save()
    assert ee.load_table(p)[NEW]["address"] == 12, "'추가·수정'을 안 누르고 저장해도 적은 내용이 저장됨"
    root.destroy()


def test_dialog_prefills_from_file():
    root, d, _p = dialog(info={"codes": [NEW], "addresses": [12, 37]})
    assert d.var_code.get() == NEW and list(d.cmb_addr.cget("values")) == ["12", "37"], "파일의 모델 코드·번지를 골라 쓰게"
    assert d.var_addr.get() == "", "번지는 추측하지 않음"
    root.destroy()


def make_app():
    home = Path(tempfile.mkdtemp(dir=TMP))
    (home / oc.SETTINGS_NAME).write_text(json.dumps({"db_path": str(home / "DB.xlsx")}), encoding="utf-8")
    oc.app_base_dir = lambda: home
    root = tk.Tk()
    root.withdraw()
    return root, oc.OneClickApp(root), home


def test_app_asks_before_run():
    root, app, home = make_app()
    f, asked, opened = make_file(), [], []
    oc.messagebox.askyesno = lambda *a, **_k: asked.append(a) or True

    def fake_dialog(_info):
        opened.append(_info["codes"])
        ee.save_table(home / ee.TABLE_NAME, {NEW: {"address": 12, "format": "auto"}})
        return True
    app.edit_eeprom_table = fake_dialog
    table = app._eeprom_table(str(f))
    assert asked and NEW in str(asked[0]) and opened == [[NEW]] and table[NEW]["address"] == 12
    asked.clear()
    assert app._eeprom_table(str(f))[NEW]["address"] == 12 and not asked, "등록한 모델은 다시 묻지 않음"
    oc.messagebox.askyesno = lambda *a, **_k: asked.append(a) or False
    other = make_file("VZZ999ABCD01")
    assert "VZZ999ABCD01" not in app._eeprom_table(str(other)) and asked, "아니오를 누르면 비운 채로 진행"
    root.destroy()


def test_app_shows_current_table():
    root, app, _home = make_app()
    assert "VMA129BLAC01 → 59" in app.var_eeprom.get(), app.var_eeprom.get()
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
