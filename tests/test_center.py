"""Tool A v1.7.5 · Tool B v0.9.3 시험: BU_Image 정리 엑셀의 가운데 정렬·가운데 맞춤 · LotID 열 너비 (두 툴 모두)
사용: python tests/test_center.py (값·이미지는 가상)"""
import sys
import tempfile
from pathlib import Path

sys.dont_write_bytecode = True
sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))
import test_ideas as t  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

TMP = Path(tempfile.mkdtemp())
VALUES = t.GOOD + [(40, 90), (70, 70)]
EMU = 9525


def check_cells(wb):
    for name in ("NG", "결과", "누락"):
        ws = wb[name]
        bad = [c.coordinate for row in ws.iter_rows() for c in row
               if (c.alignment.horizontal, c.alignment.vertical) != ("center", "center")]
        assert not bad, f"{name} 시트에 가운데가 아닌 칸: {bad[:5]}"
        longest = max(len(str(c.value)) for c in ws["A"] if c.value)
        width = ws.column_dimensions["A"].width
        assert longest + 2 <= width <= max(12, longest * 1.2 + 4), (name, "LotID 열 너비", longest, width)


def check_images(wb):
    for name in ("NG", "결과"):
        ws = wb[name]
        assert ws._images
        for img in ws._images:
            a = img.anchor
            letter = "ABCDEFG"[a._from.col]
            col_px = ws.column_dimensions[letter].width * 7 + 5
            row_px = ws.row_dimensions[a._from.row + 1].height * 96 / 72
            w, h = a.ext.width / EMU, a.ext.height / EMU
            assert abs(a._from.colOff / EMU - (col_px - w) / 2) <= 1, (name, "가로", a._from.colOff / EMU, col_px, w)
            assert abs(a._from.rowOff / EMU - max(0, (row_px - h) / 2)) <= 1, (name, "세로")


def test_tool_b():
    d = t.make_day(TMP / "b", "17", VALUES, no_image=(2,), extra_image=(7,))
    wb, _ = t.report(d)
    check_cells(wb)
    check_images(wb)


def test_empty_sheets():
    wb, _ = t.report(t.make_day(TMP / "e", "17", t.GOOD))
    check_cells(wb)


def test_one_click_single_and_batch():
    d = t.make_day(TMP / "a", "17", VALUES)
    res, _, _ = t.run_both(t.opts(d))
    wb = load_workbook(res["image_out"])
    check_cells(wb)
    check_images(wb)


def test_batch_makes_every_day():
    r = TMP / "batch"
    days = [t.make_day(r, n, VALUES) for n in ("17", "19", "24")]
    o = {k: v for k, v in t.opts(days[0]).items() if k not in ("ca_path", "lmk_path", "save_dir", "ld")}
    res = t.oi.run_batch(t.oi.scan_days(r), {**o, "db_path": str(TMP / "DB.xlsx")}, t.im.with_images(t.oc.process),
                         t.oc.detect_ld, lambda *_: None)
    assert [x["ok"] for x in res] == [True] * 3, res
    for d in days:
        assert len(list(d.glob("Daily data 통합정리_*.xlsx"))) == 1
        found = list(d.glob("BU_Image 정리_*.xlsx"))
        assert len(found) == 1
        check_cells(load_workbook(found[0]))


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
