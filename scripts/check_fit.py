# -*- coding: utf-8 -*-
"""셀 또는 병합 범위에서 텍스트가 넘칠 가능성을 근사 계산한다.

사용법:
    python check_fit.py "출력.xlsx"

글꼴의 실제 렌더링 메트릭을 사용하지 않는 사전 검사다. 경고가 없더라도
렌더링 이미지를 확인하고, 경계에 가까운 결과는 이미지로 최종 판단한다.
"""

import argparse
import math
from pathlib import Path
import sys
import unicodedata

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


DEFAULT_COL_WIDTH = 8.43
DEFAULT_ROW_HEIGHT = 15.0
CELL_PADDING_PX = 6
INK_FACTOR = 0.78
LINE_PITCH = 1.20


def column_pixels(width):
    """Excel 열 너비를 근사 픽셀로 바꾼다."""
    width = DEFAULT_COL_WIDTH if width is None else width
    return int(round(width * 12)) if width < 1 else int(round(width * 7)) + 5


def character_em(character):
    """문자 하나의 너비를 근사 em 단위로 반환한다."""
    if character == "\n":
        return 0.0
    if unicodedata.east_asian_width(character) in {"W", "F"}:
        return 1.0
    if character in " .,:;'`|!i()[]/\\-":
        return 0.30
    if character.isdigit():
        return 0.56
    if character.isupper():
        return 0.68
    return 0.53


def text_pixels(text, font):
    """텍스트의 가장 긴 줄 너비와 명시적 줄 수를 근사한다."""
    size = font.size or 11
    em_pixels = size * 96.0 / 72.0
    bold_factor = 1.06 if font.bold else 1.0
    lines = str(text).split("\n")
    width = max(sum(character_em(char) for char in line) * em_pixels * bold_factor for line in lines)
    return width, len(lines)


def merged_spans(sheet):
    """병합 범위의 좌상단 좌표를 전체 범위에 대응시킨다."""
    return {
        (merged.min_row, merged.min_col): (
            merged.min_row,
            merged.min_col,
            merged.max_row,
            merged.max_col,
        )
        for merged in sheet.merged_cells.ranges
    }


def check_sheet(sheet):
    spans = merged_spans(sheet)
    issues = []
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value in (None, ""):
                continue
            text = str(cell.value)
            if not text.strip():
                continue

            r1, c1, r2, c2 = spans.get(
                (cell.row, cell.column),
                (cell.row, cell.column, cell.row, cell.column),
            )
            available_pixels = (
                sum(
                    column_pixels(sheet.column_dimensions[get_column_letter(col)].width)
                    for col in range(c1, c2 + 1)
                )
                - CELL_PADDING_PX
            )
            available_points = sum(
                sheet.row_dimensions[row_index].height or DEFAULT_ROW_HEIGHT
                for row_index in range(r1, r2 + 1)
            )

            font = cell.font
            size = font.size or 11
            needed_pixels, explicit_lines = text_pixels(text, font)
            wraps = bool(cell.alignment and cell.alignment.wrap_text)

            if wraps:
                lines = sum(
                    max(1, math.ceil(text_pixels(line, font)[0] / max(available_pixels, 1)))
                    for line in text.split("\n")
                )
            else:
                lines = explicit_lines
                if needed_pixels > available_pixels * 0.98:
                    issues.append(
                        (
                            needed_pixels / max(available_pixels, 1),
                            sheet.title,
                            cell.coordinate,
                            text,
                            f"가로 {needed_pixels:.0f}px > 공간 {available_pixels:.0f}px",
                        )
                    )

            needed_points = (lines - 1) * size * LINE_PITCH + size * INK_FACTOR
            if needed_points > available_points:
                issues.append(
                    (
                        needed_points / max(available_points, 1),
                        sheet.title,
                        cell.coordinate,
                        text,
                        f"세로 {needed_points:.0f}pt > 공간 {available_points:.0f}pt",
                    )
                )
    return issues


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path, help="검사할 XLSX 또는 XLSM 파일")
    return parser.parse_args()


def main():
    args = parse_args()
    path = args.workbook.expanduser().resolve()
    if not path.is_file():
        print(f"파일을 찾을 수 없습니다: {path}", file=sys.stderr)
        return 1

    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):
        pass

    workbook = load_workbook(path, data_only=False, keep_vba=path.suffix.lower() == ".xlsm")
    issues = []
    for sheet in workbook.worksheets:
        issues.extend(check_sheet(sheet))
    workbook.close()
    issues.sort(reverse=True)

    if not issues:
        print("텍스트 넘침 후보가 없습니다. 렌더링 이미지로 최종 확인하세요.")
        return 0

    print(f"텍스트 넘침 후보 {len(issues)}건:")
    for ratio, sheet, coordinate, text, reason in issues:
        shown = text.replace("\n", "\\n")
        if len(shown) > 40:
            shown = shown[:40] + "…"
        print(f"  x{ratio:4.2f}  [{sheet}] {coordinate}  {shown!r}  {reason}")
    print("1.0에 가까운 값은 렌더링 이미지로 판정하고, 명확한 넘침은 치수를 수정하세요.")
    return 1


if __name__ == "__main__":
    sys.exit(main())
