"""Tool A v1.7.6 시험: 양식과 다른 모델(또는 모델 코드 없음)이 있으면 묻고 누적 DB에서 제외
사용: python tests/test_other_model.py (값·ID는 가상)"""
import sys
import tempfile
from pathlib import Path

sys.dont_write_bytecode = True
sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))
import test_ideas as t  # noqa: E402
import oneclick_models as om  # noqa: E402

oc, oi, history_db = t.oc, t.oi, t.history_db
TMP = Path(tempfile.mkdtemp())
popups = []
VDA, VMA, OTHER = "VDA129BLAC01", "VMA129BLAC01", "VDA081AYAC01"


def make_day(name, codes, root=TMP):
    """codes = LotID별 모델 코드 (빈 글자 = 지그처럼 코드 없음)"""
    d = t.make_day(root, name, [(60 + i, 85 + i) for i in range(len(codes))], images=False)
    for f in (d / "LVDataLog.csv", d / "LMK6DataLog.csv"):
        text = f.read_text(encoding="utf-8")
        for i, code in enumerate(codes):
            text = text.replace(t.lot(i), t.lot(i).replace(VMA, code) if code else f"JIG526110518{i:05d}")
        f.write_text(text, encoding="utf-8")
    return d


def paths(d):
    return [str(d / "LVDataLog.csv"), str(d / "LMK6DataLog.csv")]


def test_same_model():
    assert om.same_model(VDA, VMA), "VDA129…와 VMA129…는 같은 12.9인치(WINE)"
    assert om.same_model(VDA, "VMA129BLAC03") and om.same_model(VMA, "VMA129BLAC02"), "끝 번호만 다르면 같은 모델"
    assert not om.same_model(VDA, "VMA129BLBC01")
    assert not om.same_model(VDA, OTHER) and not om.same_model(VDA, "")


def test_find_other():
    assert om.template_code(str(t.TEMPLATE)) == VDA and om.template_code("없는 파일.xlsx") == ""
    d = make_day("17", [VMA] * 3 + [OTHER] * 2 + [""])
    assert om.find_other(paths(d), VDA) == {OTHER: 2, om.NO_CODE: 1}, "두 파일에 같이 있어도 LotID로 한 번만"
    assert om.find_other(paths(d), "") == {OTHER: 2, om.NO_CODE: 1}, "양식 코드가 없으면 가장 많은 모델 기준"
    assert om.find_other(paths(make_day("18", [VMA] * 3)), VDA) == {}
    lone = make_day("19", [VMA] * 3 + [OTHER])
    (lone / "LVDataLog.csv").write_text((lone / "LVDataLog.csv").read_text(encoding="utf-8").replace(OTHER, VMA), encoding="utf-8")
    assert om.find_other(paths(lone), VDA) == {OTHER: 1}, "LMK6에만 있어도 찾음"
    assert om.find_other([str(d / "없음.csv")], VDA) == {}


def run(d, **kw):
    lines = []
    res = oc.process(t.opts(d, make_images=False, **kw), lines.append)
    return res, "\n".join(lines), history_db.load(d / "DB.xlsx")[0] if (d / "DB.xlsx").exists() else None


def test_process_excludes_only_from_db():
    d = make_day("20", [VMA] * 3 + [OTHER] * 2 + [""])
    res, log, db = run(d, db_model=VDA)
    assert res["db"] == (3, 0) and set(db["모델코드"]) == {VMA}
    assert "누적 DB에서 제외" in log and OTHER in log and om.NO_CODE in log, log
    ws = t.load_workbook(res["out_path"]).worksheets[0]
    assert sum(1 for r in range(20, 60) if ws.cell(r, 3).value) == 6, "Daily data 엑셀은 그대로"


def test_process_includes_by_default():
    res, log, db = run(make_day("21", [VMA] * 3 + [OTHER]))
    assert res["db"] == (4, 0) and len(db) == 4 and "제외" not in log


def test_all_rows_other():
    d = make_day("22", [OTHER] * 3)
    res, log, db = run(d, db_model=VDA)
    assert res["db"] == (0, 0) and res["out_path"] and db is None and not res.get("db_error"), (res, log)


def make_app(answer, name):
    root, app = t.make_app(TMP / name)
    asked = []
    oc.messagebox.askyesno = lambda *_a, **_k: False          # EEPROM 번지 질문: 비워 두고 진행
    oc.messagebox.showwarning = oc.messagebox.showerror = oc.messagebox.showinfo = lambda *a, **_k: popups.append(a)
    oc.messagebox.askyesnocancel = lambda *a, **_k: asked.append(a) or answer
    return root, app, asked


def test_app_asks():
    d, clean = make_day("23", [VMA] * 2 + [OTHER]), make_day("24", [VMA] * 3)
    for answer, exp in ((True, (True, VDA)), (False, (True, "")), (None, (False, ""))):
        root, app, asked = make_app(answer, f"h{answer}")
        t_path = str(t.TEMPLATE)
        assert app._db_model(t_path, [("23", paths(d)), ("24", paths(clean))]) == exp, answer
        assert len(asked) == 1 and OTHER in str(asked[0]) and "23" in str(asked[0]) and "24 " not in str(asked[0][1]), asked
        asked.clear()
        assert app._db_model(t_path, [("24", paths(clean))]) == (True, "") and not asked, "같은 모델뿐이면 묻지 않음"
        app.var_db.set(False)
        assert app._db_model(t_path, [("23", paths(d))]) == (True, "") and not asked, "DB에 안 넣으면 묻지 않음"
        root.destroy()


def test_buttons_pass_answer():
    d = make_day("25", [VMA] * 2 + [OTHER])
    seen = []
    for answer in (True, False, None):
        root, app, _ = make_app(answer, f"b{answer}")
        app.run = lambda opts: seen.append(("run", opts["db_model"]))
        app._run_batch = lambda days, opts: seen.append(("batch", opts["db_model"]))
        for e, v in ((app.ent_ca, paths(d)[0]), (app.ent_lmk, paths(d)[1]), (app.ent_save, str(d)), (app.ent_temp, str(t.TEMPLATE))):
            app._set(e, v)
        app.start_process()
        app.btn_run.state_ = "idle"

        class Fake(t.tk.Toplevel):
            def __init__(self, *_a):
                super().__init__(root)
                self.result = [x for x in oi.scan_days(TMP) if x["name"] == "25"]
                self.after(1, self.destroy)
        oc.BatchDialog = Fake
        app.start_batch()
        root.update()
        for th in t_threads():
            th.join(2)
        root.destroy()
    assert sorted(seen) == sorted([("run", VDA), ("batch", VDA), ("run", ""), ("batch", "")]), seen


def t_threads():
    import threading
    return [x for x in threading.enumerate() if x is not threading.current_thread() and x.daemon]


def test_batch_run():
    r = TMP / "multi"
    r.mkdir()
    for n, codes in (("26", [VMA] * 2 + [OTHER]), ("27", [VMA] * 3)):
        make_day(n, codes, r)
    d = r / "26"
    o = {k: v for k, v in t.opts(d, make_images=False).items() if k not in ("ca_path", "lmk_path", "save_dir", "ld")}
    res = oi.run_batch(oi.scan_days(r), {**o, "db_model": VDA}, oc.process, oc.detect_ld, lambda *_: None)
    assert [x["ok"] for x in res] == [True, True] and res[0]["db"] == (2, 0) and sum(res[1]["db"]) == 3, res      # 같은 LotID·같은 값은 중복 처리
    assert set(history_db.load(d / "DB.xlsx")[0]["모델코드"]) == {VMA}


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
