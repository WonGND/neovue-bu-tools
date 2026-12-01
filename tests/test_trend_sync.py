"""트렌드 v0.8.1 시험: OneClick이 넣은 DB 행을 트렌드가 덮어쓰지 않음 · 자동 갱신
사용: python tests/test_trend_sync.py"""
import json
import os
import sys
import tempfile
import time
import tkinter as tk
from pathlib import Path

sys.dont_write_bytecode = True
sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "common"), str(ROOT / "Trend")]
import pandas as pd  # noqa: E402

import BU_trend_report as app_mod  # noqa: E402
import history_db as db  # noqa: E402

popups, _keep = [], []
for _n in ("showinfo", "showwarning", "showerror"):
    setattr(app_mod.messagebox, _n, lambda *a, **_k: popups.append(a))
app_mod.DND_FILES = None


def rows(day, n, label=""):
    return pd.DataFrame({"LotID": [f"L{day}{i:04d}" for i in range(n)], "모델명": "WINE",
                         "측정일시": pd.Timestamp(f"2026-11-{day}"), "WU": [85 + i * .01 for i in range(n)],
                         "BU": [60 + i * .01 for i in range(n)], "이벤트(수동)": label, "출처": "Tool A v1.7.1"})


def make():
    home = Path(tempfile.mkdtemp())
    path = home / "db.xlsx"
    db.append_rows(path, rows("03", 5, "TEST"))
    (home / app_mod.SETTINGS_NAME).write_text(json.dumps({"db_path": str(path)}), encoding="utf-8")
    app_mod.app_base_dir = lambda: home
    root = tk.Tk()
    root.withdraw()
    a = app_mod.TrendApp(root)
    done = []
    a.saver.on_done = lambda *args: done.append(args)

    def settle():
        a.saver.flush(30)
        time.sleep(.2)
        while done:
            a._saved(*done.pop(0))
        root.update_idletasks()
    popups.clear()
    _keep.append((root, a))
    return root, a, path, settle


def count(path):
    return len(db.load(path)[0])


def append(path, day, n):
    time.sleep(.05)
    db.append_rows(path, rows(day, n))


def delete(a):
    a._apply(lambda d, e: db.delete_rows_df(d, e, [("TEST", "2026-11-03|WINE")])[:2], "del", backup=True)


def test_undo_keeps_tool_a_rows():
    root, a, path, settle = make()
    delete(a)
    settle()
    append(path, "17", 4)
    a.undo()
    settle()
    assert count(path) == 4 and len(a.data) == 4, (count(path), len(a.data))
    assert popups, "되돌리지 않은 이유를 알림"


def test_undo_still_works():
    root, a, path, settle = make()
    delete(a)
    settle()
    assert count(path) == 0
    a.undo()
    settle()
    assert count(path) == 5 and not popups, popups


def test_consecutive_edits_saved():
    root, a, path, settle = make()
    for name in ("A", "B", "C"):
        old = a._events_with_data()[0]
        a._apply(lambda d, e, n=name, o=old: db.set_label_df(d, e, [(o, "2026-11-03|WINE")], n)[:2], name)
    settle()
    assert set(db.load(path)[0][db.LABEL]) == {"C"} and not popups, popups


def test_saver_never_overwrites_changed_file():
    root, a, path, settle = make()
    stale, ev = a.data, a.events
    append(path, "17", 4)
    a.saver.save(a.db_path, stale, ev, expected=a._disk_mtime)        # 확인 직후 OneClick이 끼어든 상황
    settle()
    assert count(path) == 9 and len(a.data) == 9, (count(path), len(a.data))
    assert popups


def test_auto_refresh():
    root, a, path, settle = make()
    append(path, "17", 4)
    a._poll()
    assert len(a.data) == 9 and "U" in a.tv.get_children(), "열려 있는 화면에 자동 반영"
    a.busy = True
    append(path, "19", 3)
    a._poll()
    assert len(a.data) == 9, "작업 중에는 갱신하지 않음"
    a.busy = False
    a._poll()
    assert len(a.data) == 12 and not popups


def test_append_rows_retries_on_change():
    path = Path(tempfile.mkdtemp()) / "db.xlsx"
    db.append_rows(path, rows("03", 5))
    real, calls = db.merge_rows, []

    def racing(data, new, label_dups=False):
        if not calls:                                   # 읽은 뒤 저장 전에 다른 프로그램이 저장
            calls.append(1)
            time.sleep(.05)
            d, e = db.load(path)
            db.save(path, real(d, rows("10", 2))[0], e)
        return real(data, new, label_dups)
    db.merge_rows = racing
    try:
        st = db.append_rows(path, rows("17", 4))
    finally:
        db.merge_rows = real
    assert count(path) == 11 and st["added"] == 4 and st["total"] == 11, (count(path), st)


if __name__ == "__main__":
    bad = 0
    for name, fn in [(k, v) for k, v in list(globals().items()) if k.startswith("test_")]:
        try:
            fn()
            print("OK  ", name, flush=True)
        except Exception as exc:
            bad += 1
            print("FAIL", name, type(exc).__name__, exc, flush=True)
    os._exit(1 if bad else 0)
