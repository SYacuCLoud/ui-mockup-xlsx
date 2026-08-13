# -*- coding: utf-8 -*-
"""셀을 격자로 사용해 UI 목업 XLSX를 그릴 때 쓰는 공통 도우미."""

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

KR = "맑은 고딕"
EN = "Segoe UI"

DARK = {
    "page": "0F1216",
    "bar": "191F26",
    "card": "1B222A",
    "head": "232C36",
    "line": "39424E",
    "box": "0E141A",
    "box_line": "3A4653",
    "text": "FFFFFF",
    "sub": "C9D4DF",
    "weak": "8FA0B0",
    "empty": "4A5563",
    "accent": "22C55E",
    "acc_head": "1E4A2C",
    "acc_card": "14301E",
    "acc_box": "0B2A15",
    "acc_text": "7BEFA6",
}

DOC = {
    "title": "111827",
    "text": "1F2937",
    "muted": "6B7280",
    "head_bg": "1F2937",
    "band": "F3F4F6",
    "line": "D1D5DB",
    "acc_bg": "E7F7EE",
    "acc_text": "15803D",
    "acc_line": "16A34A",
}


def _validate_range(r1, c1, r2, c2):
    if min(r1, c1, r2, c2) < 1 or r2 < r1 or c2 < c1:
        raise ValueError(f"잘못된 셀 범위: ({r1}, {c1})..({r2}, {c2})")


def grid_sheet(ws, last_col, width=2.6, tab_color=None):
    """목업 시트의 열 너비를 통일하고 눈금선을 숨긴다."""
    if last_col < 1 or width <= 0:
        raise ValueError("last_col과 width는 양수여야 합니다.")
    ws.sheet_view.showGridLines = False
    if tab_color:
        ws.sheet_properties.tabColor = tab_color
    for col in range(1, last_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = width


def doc_sheet(ws, widths, tab_color=None):
    """문서 시트의 열 너비를 지정하고 눈금선을 숨긴다."""
    ws.sheet_view.showGridLines = False
    if tab_color:
        ws.sheet_properties.tabColor = tab_color
    for column, width in widths.items():
        if width <= 0:
            raise ValueError(f"열 너비는 양수여야 합니다: {column}={width}")
        ws.column_dimensions[column].width = width


def fill(color):
    """6자리 RGB 또는 8자리 ARGB 단색 채우기를 만든다."""
    normalized = color.lstrip("#")
    if len(normalized) not in (6, 8):
        raise ValueError(f"색상은 6자리 RGB 또는 8자리 ARGB여야 합니다: {color}")
    return PatternFill("solid", fgColor=normalized)


def paint(ws, r1, c1, r2, c2, color):
    """지정 범위를 한 색으로 채운다. 실제 화면 블록에만 사용한다."""
    _validate_range(r1, c1, r2, c2)
    pattern = fill(color)
    for row in range(r1, r2 + 1):
        for col in range(c1, c2 + 1):
            ws.cell(row=row, column=col).fill = pattern


def _check_overlap(ws, r1, c1, r2, c2):
    """새 병합 범위가 기존 병합 범위와 부분적으로 겹치면 중단한다."""
    for merged in ws.merged_cells.ranges:
        existing = (merged.min_row, merged.min_col, merged.max_row, merged.max_col)
        if existing == (r1, c1, r2, c2):
            return
        overlaps = (
            r1 <= merged.max_row
            and r2 >= merged.min_row
            and c1 <= merged.max_col
            and c2 >= merged.min_col
        )
        if overlaps:
            new_range = (
                f"{get_column_letter(c1)}{r1}:"
                f"{get_column_letter(c2)}{r2}"
            )
            raise ValueError(
                f"[{ws.title}] 병합 충돌: 새 범위 {new_range}가 "
                f"기존 {merged.coord}와 겹칩니다."
            )


def put(
    ws,
    row,
    c1,
    c2,
    text,
    *,
    font,
    color=None,
    align="center",
    valign="center",
    wrap=False,
    indent=0,
):
    """한 행의 셀 범위를 병합하고 좌상단 셀에 텍스트를 넣는다."""
    _validate_range(row, c1, row, c2)
    if c2 > c1:
        _check_overlap(ws, row, c1, row, c2)
        ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
    cell = ws.cell(row=row, column=c1, value=text)
    cell.font = font
    if color:
        cell.fill = fill(color)
    cell.alignment = Alignment(
        horizontal=align,
        vertical=valign,
        wrap_text=wrap,
        indent=indent,
    )
    return cell


def put_block(
    ws,
    r1,
    c1,
    r2,
    c2,
    text,
    *,
    font,
    color=None,
    align="left",
    valign="top",
    indent=1,
):
    """여러 행과 열을 병합해 줄 바꿈이 가능한 설명 블록을 만든다."""
    _validate_range(r1, c1, r2, c2)
    _check_overlap(ws, r1, c1, r2, c2)
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    cell = ws.cell(row=r1, column=c1, value=text)
    cell.font = font
    if color:
        cell.fill = fill(color)
    cell.alignment = Alignment(
        horizontal=align,
        vertical=valign,
        wrap_text=True,
        indent=indent,
    )
    return cell


def box_border(ws, r1, c1, r2, c2, color, style="thin"):
    """범위 내부에는 선을 만들지 않고 외곽선만 그린다."""
    _validate_range(r1, c1, r2, c2)
    side = Side(style=style, color=color.lstrip("#"))
    for col in range(c1, c2 + 1):
        top = ws.cell(row=r1, column=col)
        bottom = ws.cell(row=r2, column=col)
        top.border = Border(
            left=top.border.left,
            right=top.border.right,
            top=side,
            bottom=top.border.bottom,
        )
        bottom.border = Border(
            left=bottom.border.left,
            right=bottom.border.right,
            top=bottom.border.top,
            bottom=side,
        )
    for row in range(r1, r2 + 1):
        left = ws.cell(row=row, column=c1)
        right = ws.cell(row=row, column=c2)
        left.border = Border(
            left=side,
            right=left.border.right,
            top=left.border.top,
            bottom=left.border.bottom,
        )
        right.border = Border(
            left=right.border.left,
            right=side,
            top=right.border.top,
            bottom=right.border.bottom,
        )


def row_heights(ws, start_row, heights):
    """start_row부터 행 높이를 포인트 단위로 지정한다."""
    if start_row < 1 or any(height <= 0 for height in heights):
        raise ValueError("행 번호와 행 높이는 양수여야 합니다.")
    for offset, height in enumerate(heights):
        ws.row_dimensions[start_row + offset].height = height


def col_span_px(ws, c1, c2):
    """열 범위의 표시 너비를 근사 픽셀로 계산한다."""
    if c1 < 1 or c2 < c1:
        raise ValueError(f"잘못된 열 범위: {c1}..{c2}")
    total = 0
    for col in range(c1, c2 + 1):
        width = ws.column_dimensions[get_column_letter(col)].width or 8.43
        total += int(round(width * 7)) + 5 if width >= 1 else int(round(width * 12))
    return total


def table_header(
    ws,
    row,
    cols,
    *,
    bg=None,
    fg="FFFFFF",
    size=9.5,
    height=21,
    align=None,
    wide_px=120,
):
    """문서 시트용 표 머리글을 만든다.

    cols는 ``[(제목, 시작 열, 끝 열), ...]`` 형식이다.
    """
    bg = bg or DOC["head_bg"]
    for title, c1, c2 in cols:
        text_align = align or ("left" if col_span_px(ws, c1, c2) > wide_px else "center")
        put(
            ws,
            row,
            c1,
            c2,
            title,
            font=Font(name=KR, size=size, bold=True, color=fg),
            color=bg,
            align=text_align,
            indent=1 if text_align == "left" else 0,
        )
    ws.row_dimensions[row].height = height


def swatch_row(
    ws,
    row,
    name,
    hex_color,
    desc,
    *,
    name_col=2,
    swatch_col=3,
    desc_col=4,
    height=20,
):
    """결정 사항 시트에 색상 이름, 견본, 설명을 한 행으로 넣는다."""
    put(
        ws,
        row,
        name_col,
        name_col,
        name,
        font=Font(name=KR, size=10, color=DOC["text"]),
        align="left",
        indent=1,
    )
    put(
        ws,
        row,
        swatch_col,
        swatch_col,
        "",
        font=Font(name=EN, size=10),
        color=hex_color,
    )
    box_border(ws, row, swatch_col, row, swatch_col, DOC["line"])
    put(
        ws,
        row,
        desc_col,
        desc_col,
        desc,
        font=Font(name=KR, size=10, color=DOC["text"]),
        align="left",
        indent=1,
    )
    ws.row_dimensions[row].height = height


def page_setup(sh, *, fit_height=1, landscape=True, print_area=None):
    """시트를 A4 너비 한 페이지에 맞추고 선택적으로 인쇄 영역을 지정한다."""
    if landscape:
        sh.page_setup.orientation = "landscape"
    sh.page_setup.paperSize = sh.PAPERSIZE_A4
    sh.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    sh.page_setup.fitToWidth = 1
    sh.page_setup.fitToHeight = fit_height
    sh.print_options.horizontalCentered = True
    if print_area:
        sh.print_area = print_area
