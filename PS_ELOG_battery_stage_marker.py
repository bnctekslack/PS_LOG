#!/usr/bin/env python3
import argparse
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter


# Column Configuration (1-based index)
COL_MODE_CODE = 9   # I column: CC/CV code
COL_BAT_MODE = 10   # J column: Charge/Discharge
COL_MARK_INSERT = 20  # Insert marker columns between S and original T.
COL_MARK_STAGE = 20   # T column: Stage Label (cs1, ce1...)
COL_MARK_MODE = 21    # U column: Mode Label (CC start...)
COL_MARK_FLAG = 22    # V column: Filter Flag
DATETIME_HEADER = "DateTime"
DATETIME_FORMAT = "yyyy-mm-dd hh:mm:ss"

def find_data_bounds(ws, col_idx, start_row):
    max_row = ws.max_row
    first = None
    last = None
    for r in range(start_row, max_row + 1):
        val = ws.cell(row=r, column=col_idx).value
        if val is not None and str(val).strip() != "":
            if first is None:
                first = r
            last = r
    return first, last


def fill_row(ws, row_idx, fill, end_col):
    for c in range(1, end_col + 1):
        ws.cell(row=row_idx, column=c).fill = fill


def find_column_by_header(ws, header_name, header_row=1):
    for c in range(1, ws.max_column + 1):
        value = ws.cell(row=header_row, column=c).value
        if isinstance(value, str) and value.strip() == header_name:
            return c
    return None


def format_datetime_column(ws, header_row=1):
    datetime_col = find_column_by_header(ws, DATETIME_HEADER, header_row)
    if datetime_col is None:
        return

    for r in range(header_row + 1, ws.max_row + 1):
        cell = ws.cell(row=r, column=datetime_col)
        if cell.value is not None and str(cell.value).strip() != "":
            cell.number_format = DATETIME_FORMAT


def process_workbook(input_path, output_path, sheet_name, start_row):
    wb = load_workbook(input_path)
    ws = wb[sheet_name] if sheet_name else wb.active

    header_row = 1
    format_datetime_column(ws, header_row)

    ws.insert_cols(COL_MARK_INSERT, amount=3)
    ws.cell(row=header_row, column=COL_MARK_STAGE).value = "충방전단계"
    ws.cell(row=header_row, column=COL_MARK_MODE).value = "충방전모드"
    ws.cell(row=header_row, column=COL_MARK_FLAG).value = "충방전"

    first_row, last_row = find_data_bounds(ws, COL_BAT_MODE, start_row)
    if first_row is None:
        wb.save(output_path)
        return

    yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    orange = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    max_col = max(ws.max_column, COL_MARK_STAGE, COL_MARK_MODE, COL_MARK_FLAG)

    def norm(val):
        return str(val).strip() if val is not None else ""

    stage_c = 0
    stage_d = 0

    r = first_row
    while r <= last_row:
        mode = norm(ws.cell(row=r, column=COL_BAT_MODE).value)
        if mode == "":
            r += 1
            continue

        seg_start = r
        seg_end = r
        r += 1
        while r <= last_row and norm(ws.cell(row=r, column=COL_BAT_MODE).value) == mode:
            seg_end = r
            r += 1

        if mode.lower() == "charge":
            stage_c += 1
            ws.cell(row=seg_start, column=COL_MARK_STAGE).value = f"cs{stage_c}"
            ws.cell(row=seg_end, column=COL_MARK_STAGE).value = f"ce{stage_c}"
            fill_row(ws, seg_start, yellow, max_col)
            fill_row(ws, seg_end, yellow, max_col)
        elif mode.lower() == "discharge":
            stage_d += 1
            ws.cell(row=seg_start, column=COL_MARK_STAGE).value = f"ds{stage_d}"
            ws.cell(row=seg_end, column=COL_MARK_STAGE).value = f"de{stage_d}"
            fill_row(ws, seg_start, orange, max_col)
            fill_row(ws, seg_end, orange, max_col)

    def mode_label(val):
        if val == 16576 or (isinstance(val, str) and val.strip().upper() == "CC"):
            return "CC"
        if val == 16704 or (isinstance(val, str) and val.strip().upper() == "CV"):
            return "CV"
        return ""

    r = first_row
    while r <= last_row:
        val = ws.cell(row=r, column=COL_MODE_CODE).value
        label = mode_label(val)
        battery_mode = norm(ws.cell(row=r, column=COL_BAT_MODE).value).lower()
        if label == "":
            r += 1
            continue

        seg_start = r
        seg_end = r
        r += 1
        while r <= last_row:
            next_label = mode_label(ws.cell(row=r, column=COL_MODE_CODE).value)
            next_battery_mode = norm(ws.cell(row=r, column=COL_BAT_MODE).value).lower()
            if next_battery_mode != battery_mode:
                break
            if next_label == "":
                seg_end = r
                r += 1
                continue
            if next_label != label:
                break
            seg_end = r
            r += 1

        ws.cell(row=seg_start, column=COL_MARK_MODE).value = f"{label} start"
        ws.cell(row=seg_end, column=COL_MARK_MODE).value = f"{label} end"

    stage_col = get_column_letter(COL_MARK_STAGE)
    mode_col = get_column_letter(COL_MARK_MODE)
    for r in range(first_row, last_row + 1):
        ws.cell(row=r, column=COL_MARK_FLAG).value = (
            f'=OR({stage_col}{r}<>"", {mode_col}{r}<>"")'
        )

    filter_start = get_column_letter(COL_MARK_STAGE)
    filter_end = get_column_letter(COL_MARK_FLAG)
    ws.auto_filter.ref = f"{filter_start}{header_row}:{filter_end}{last_row}"
    ws.auto_filter.add_filter_column(COL_MARK_FLAG - COL_MARK_STAGE, ["TRUE"])

    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(description="Mark charge/discharge stages in Excel.")
    parser.add_argument(
        "inputs",
        nargs="*",
        help="Input Excel files (.xlsx). If omitted, all non-marked .xlsx files in the current folder are processed.",
    )
    parser.add_argument("--sheet", help="Sheet name (default: active sheet)")
    parser.add_argument("--start-row", type=int, default=2, help="Data start row (default: 2)")
    args = parser.parse_args()

    input_paths = [Path(p) for p in args.inputs] if args.inputs else []
    if not input_paths:
        input_paths = sorted(
            p
            for p in Path.cwd().glob("*.xlsx")
            if not p.name.startswith("~$") and not p.stem.endswith("_marked")
        )

    if not input_paths:
        raise SystemExit("변환할 엑셀 파일을 찾을 수 없습니다.")

    for input_path in input_paths:
        if not input_path.is_file():
            print(f"건너뜀: {input_path} (파일이 존재하지 않음)")
            continue
        output_path = input_path.with_name(f"{input_path.stem}_marked{input_path.suffix}")
        print(f"{input_path.name} -> {output_path.name} 처리 중...")
        process_workbook(str(input_path), str(output_path), args.sheet, args.start_row)
        print(f"완료: {output_path.name}")


if __name__ == "__main__":
    main()
