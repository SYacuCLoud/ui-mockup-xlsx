# -*- coding: utf-8 -*-
"""기존 XLSX의 값과 주요 레이아웃 정보를 텍스트로 출력한다.

사용법:
    python dump_xlsx.py "기존.xlsx"
"""

import argparse
from pathlib import Path
import sys

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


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
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        print(f"지원하지 않는 확장자입니다: {path.suffix}", file=sys.stderr)
        return 1

    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):
        pass

    workbook = load_workbook(path, data_only=False, keep_vba=path.suffix.lower() == ".xlsm")
    print("FILE:", path)
    print("SHEETS:", workbook.sheetnames)
    print("DEFINED_NAMES:", sorted(workbook.defined_names))

    for sheet in workbook.worksheets:
        print("=" * 72)
        print(f"## {sheet.title} dims={sheet.dimensions} state={sheet.sheet_state}")
        print("MERGED:", ", ".join(str(item) for item in sheet.merged_cells.ranges) or "-")

        widths = []
        for index in range(1, sheet.max_column + 1):
            letter = get_column_letter(index)
            dimension = sheet.column_dimensions[letter]
            if dimension.width is not None:
                widths.append(f"{letter}={dimension.width:g}")
        print("COLUMN_WIDTHS:", ", ".join(widths) or "-")

        heights = []
        for index in range(1, sheet.max_row + 1):
            height = sheet.row_dimensions[index].height
            if height is not None:
                heights.append(f"{index}={height:g}")
        print("ROW_HEIGHTS:", ", ".join(heights) or "-")
        print("PRINT_AREA:", sheet.print_area or "-")

        for row in sheet.iter_rows():
            for cell in row:
                if cell.value not in (None, ""):
                    value = str(cell.value).replace("\r", "\\r").replace("\n", "\\n")
                    print(f"{cell.coordinate}\t{value}")
    workbook.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())

