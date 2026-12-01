"""Tool A v1.7.1 시험: 모델별 EEPROM 번지표 · 10진수 → Hex · 모델 코드 · DB 열 전환 (값·ID는 가상)
사용: python tests/test_eeprom_model.py"""
import importlib.util
import json
import sys
import tempfile
from pathlib import Path

sys.dont_write_bytecode = True
sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("oneclick", ROOT / "OneClick" / "One_click_정리.py")
oc = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oc)
import eeprom as ee  # noqa: E402
import history_db as db  # noqa: E402
import pandas as pd  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

sys.path.insert(0, str(ROOT / "Trend"))
TEMPLATE = ROOT / "OneClick" / "양식_Daily data_BU설비_광학데이터_날짜.xlsx"
TMP = Path(tempfile.mkdtemp())
VMA, VDA, NEW = "VMA129BLAC01", "VDA129BLAC01", "VXA123ABCD01"


def frame(code, **cols):
    n = len(next(iter(cols.values())))
    return pd.DataFrame({"Panel_ID": [f"XX{i:03d}{code}261117A{i:05d}" for i in range(n)], **cols})


def test_detect_base():
    assert ee.detect_base(["06", "1B", "21"]) == "hex"
    assert ee.detect_base(["6", "27", "255", "100"]) == "dec"
    assert ee.detect_base(["16", "21", "22"]) is None, "글자도 100 이상도 없으면 추측하지 않음"
    assert ee.detect_base([None, "", "NG"]) is None


def test_dec_to_hex():
    for raw, exp in (("27", "1B"), ("6", "06"), ("255", "FF"), ("0", "00"), ("27.0", "1B")):
        assert ee.to_hex(raw, "dec") == exp, (raw, ee.to_hex(raw, "dec"))
    assert ee.to_hex("256", "dec") == "256" and ee.to_hex("NG", "dec") == "NG", "범위 밖·숫자 아님은 그대로"
    assert ee.to_hex("21", "hex") == "21" and ee.to_hex("1e", "hex") == "1E"
    assert ee.to_hex(None, "dec") is None


def test_apply_by_model():
    table = {VMA: {"address": 59, "format": "auto"}, VDA: {"address": 37, "format": "auto"}}
    df = pd.concat([frame(VMA, EEPROM_59=["1B", "21"], EEPROM_37=["0A", "01"]),
                    frame(VDA, EEPROM_59=["1", "2"], EEPROM_37=["27", "200"]),
                    frame(NEW, EEPROM_59=["1C", "1D"], EEPROM_37=["0B", "0C"])], ignore_index=True)
    before = df.copy()
    out, logs = ee.apply(df, table)
    assert df.equals(before), "원본을 바꾸지 않음"
    assert out[ee.VALUE].tolist() == ["1B", "21", "1B", "C8", None, None], out[ee.VALUE].tolist()
    assert out[ee.ADDR].tolist() == [59, 59, 37, 37, None, None]
    text = "\n".join(logs)
    assert "10진수" in text and VDA in text and NEW in text and "번지표" in text, text


def test_forced_format_and_missing_column():
    out, _ = ee.apply(frame(VMA, EEPROM_59=["16", "21"]), {VMA: {"address": 59, "format": "dec"}})
    assert out[ee.VALUE].tolist() == ["10", "15"]
    out, logs = ee.apply(frame(VMA, EEPROM_59=["16", "21"]), {VMA: {"address": 59, "format": "auto"}})
    assert out[ee.VALUE].tolist() == ["16", "21"] and "판단" in "\n".join(logs)
    out, logs = ee.apply(frame(VMA, EEPROM_59=["1B"]), {VMA: {"address": 77, "format": "auto"}})
    assert out[ee.VALUE].tolist() == [None] and "EEPROM_77" in "\n".join(logs)


def test_table_file():
    p = TMP / ee.TABLE_NAME
    assert ee.load_table(p)[VMA]["address"] == 59 and p.exists(), "없으면 기본 번지표를 만듦"
    p.write_text(json.dumps({"models": {NEW: {"address": 12}}}), encoding="utf-8")
    assert ee.load_table(p) == {NEW: {"address": 12, "format": "auto"}}
    for bad in ('{"models": {"X": {"address": "a"}}}', '{"models": {"X": {"address": 1, "format": "oct"}}}',
                '{"models": {"X": {"address": true}}}', "[1]", "{"):
        p.write_text(bad, encoding="utf-8")
        try:
            ee.load_table(p)
        except ValueError as exc:
            assert "번지표" in str(exc)
        else:
            raise AssertionError("잘못된 번지표를 받아들임: " + bad)


def make_files(code, values, col="EEPROM_59"):
    d = Path(tempfile.mkdtemp(dir=TMP))
    ca = [f"Time,Panel,Panel_ID,Judge,White_SX,White_SY,White_LV,Red_X,Red_Y,Green_X,Green_Y,Blue_X,Blue_Y,Black_LV,{col},EEPROM_Verify"]
    lm = ["Time,Panel,Panel_ID,Judge,Black_Uniformity,White_Uniformity"]
    for i, v in enumerate(values):
        pid = f"XX-{i:03d}-{code}261117A{i:05d}"
        ca.append(f"2026.11.17 09:{i:02d}:00,P1,{pid},OK,0.29,0.32,900.1,0.64,0.35,0.29,0.65,0.14,0.06,0.65,{v},OK")
        lm.append(f"2026.11.17 09:{i:02d}:30,P1,{pid},OK,{60 + i},{88 - i}")
    (d / "LVDataLog.csv").write_text("\n".join(ca) + "\n")
    (d / "LMK6DataLog.csv").write_text("\n".join(lm) + "\n")
    return d


def run(d, **kw):
    lines = []
    res = oc.process({"ca_path": str(d / "LVDataLog.csv"), "lmk_path": str(d / "LMK6DataLog.csv"), "template_path": str(TEMPLATE),
                      "save_dir": str(d), "make_individual": True, "make_cpk": True, "ld": False, "append_db": True,
                      "db_path": str(d / "DB.xlsx"), **kw}, lines.append)
    return load_workbook(res["out_path"]), db.load(d / "DB.xlsx")[0], "\n".join(lines)


def test_process_model_code_and_decimal():
    wb, data, log = run(make_files(VMA, ["6", "27", "200"]))
    ws = wb.worksheets[0]
    assert ws["R2"].value == "WINE" and ws["R3"].value == VMA, (ws["R2"].value, ws["R3"].value)
    assert VMA in log and "10진수" in log, log
    assert [ws.cell(r, 27).value for r in range(20, 23)] == ["06", "1B", "C8"]
    assert data["EEPROM_값"].tolist() == ["06", "1B", "C8"] and [int(x) for x in data["EEPROM_번지"]] == [59] * 3
    assert set(data["모델명"]) == {"WINE"} and set(data["모델코드"]) == {VMA}
    assert VMA in str([c.value for r in wb["공정능력_BU_WU"].iter_rows(max_row=5) for c in r]), "공정능력 시트도 VMA"
    ws2 = run(make_files(VDA, ["1B", "0A"]))[0].worksheets[0]
    assert ws2["R3"].value == VDA, "VDA 제품은 VDA 그대로"


def test_process_unknown_model():
    wb, data, log = run(make_files(NEW, ["1B", "0A"]))
    assert wb.worksheets[0].cell(20, 27).value is None and "번지표" in log and NEW in log
    assert data["EEPROM_값"].isna().all()
    wb, data, _ = run(make_files(NEW, ["1B", "0A"], col="EEPROM_12"), eeprom_table={NEW: {"address": 12, "format": "auto"}})
    assert wb.worksheets[0].cell(20, 27).value == "1B" and int(data["EEPROM_번지"].iloc[0]) == 12


def test_old_db_migrates():
    p = TMP / "old.xlsx"
    old = pd.DataFrame({"LotID": ["A", "B", "C"], "모델명": "WINE", "측정일시": pd.Timestamp("2026-11-03"),
                        "WU": [88, 87, 86], "BU": [60, 61, 62], "EEPROM_59": ["06", "1B", "None"]})
    with pd.ExcelWriter(p) as w:
        old.to_excel(w, sheet_name="data", index=False)
    data, events = db.load(p)
    assert data["EEPROM_값"].tolist()[:2] == ["06", "1B"] and pd.isna(data["EEPROM_값"].iloc[2])
    assert int(data["EEPROM_번지"].iloc[0]) == 59 and pd.isna(data["EEPROM_번지"].iloc[2])
    db.save(p, data, events)
    again, _ = db.load(p)
    assert again["EEPROM_값"].tolist()[:2] == ["06", "1B"] and "EEPROM_59" not in again


def test_trend_reads_daily_file():
    import trend_report as tr
    d = make_files(VMA, ["1B", "0A"])
    run(d)
    f = next(d.glob("Daily data*.xlsx"))
    rows = tr.rows_for_db(tr.parse_daily_file(f), pd.Timestamp("2026-11-17").date(), f, "E")
    assert rows["EEPROM_값"].tolist() == ["1B", "0A"]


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
