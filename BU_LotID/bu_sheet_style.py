"""BU_Image 정리 엑셀의 기본 서식: 가운데 정렬 · 가운데 맞춤 (글자와 이미지) · LotID 열 너비"""
from __future__ import annotations

from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Alignment
from openpyxl.utils import column_index_from_string
from openpyxl.utils.units import pixels_to_EMU

CENTER = Alignment(horizontal="center", vertical="center")
MIN_ROW_PT = 25
MIN_WIDTH, CHAR_WIDTH, MARGIN = 12, 1.15, 3      # 영문 대문자는 기준 글자(숫자)보다 조금 넓음


def center_cells(ws) -> None:
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = CENTER


def fit_lot_column(ws) -> None:
    """첫 열(LotID) 너비를 가장 긴 글자에 맞춤"""
    longest = max((len(str(cell.value)) for cell in ws["A"] if cell.value is not None), default=0)
    ws.column_dimensions["A"].width = max(MIN_WIDTH, round(longest * CHAR_WIDTH + MARGIN, 1))


def apply_default(ws) -> None:
    center_cells(ws)
    fit_lot_column(ws)


def _column_px(ws, letter: str) -> int:
    return int(ws.column_dimensions[letter].width * 7 + 5)


def place_images(ws, row: int, images: dict) -> None:
    """{열 글자: 이미지}를 한 행의 칸 가운데에 넣고 행 높이를 맞춤 (열 너비를 먼저 정해 둘 것)"""
    images = {letter: img for letter, img in images.items() if img}
    height = max([MIN_ROW_PT, *(int(img.height * 0.75) for img in images.values())])
    ws.row_dimensions[row].height = height
    for letter, img in images.items():
        dx = max(0, (_column_px(ws, letter) - img.width) / 2)
        dy = max(0, (height * 96 / 72 - img.height) / 2)
        start = AnchorMarker(col=column_index_from_string(letter) - 1, colOff=pixels_to_EMU(dx),
                             row=row - 1, rowOff=pixels_to_EMU(dy))
        img.anchor = OneCellAnchor(_from=start, ext=XDRPositiveSize2D(pixels_to_EMU(img.width), pixels_to_EMU(img.height)))
        ws.add_image(img)
