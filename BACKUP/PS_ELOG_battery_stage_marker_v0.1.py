#!/usr/bin/env python3
import argparse
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter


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


def main():
    parser = argparse.ArgumentParser(description="Mark charge/discharge stages in Excel.")
    default_input = "PS2_ELOG_20260112_183633.xlsx"
    default_output = "PS2_ELOG_20260112_183633_marked.xlsx"
    parser.add_argument("input", nargs="?", default=default_input, help="Input Excel file (.xlsx)")
    parser.add_argument("output", nargs="?", default=default_output, help="Output Excel file (.xlsx)")
    parser.add_argument("--sheet", help="Sheet name (default: active sheet)")
    parser.add_argument("--start-row", type=int, default=2, help="Data start row (default: 2)")
    args = parser.parse_args()

    wb = load_workbook(args.input)
    ws = wb[args.sheet] if args.sheet else wb.active

    col_i = 9   # I column
    col_j = 10  # J column
    col_v = 22  # V column
    col_w = 23  # W column
    col_x = 24  # X column
    header_row = 1

    ws.cell(row=header_row, column=col_v).value = "충방전단계"
    ws.cell(row=header_row, column=col_w).value = "충방전모드"
    ws.cell(row=header_row, column=col_x).value = "충방전"

    first_row, last_row = find_data_bounds(ws, col_j, args.start_row)
    if first_row is None:
        wb.save(args.output)
        return

    yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    orange = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    max_col = max(ws.max_column, col_v, col_w, col_x)

    def norm(val):
        return str(val).strip() if val is not None else ""

    stage_c = 0
    stage_d = 0

    r = first_row
    while r <= last_row:
        mode = norm(ws.cell(row=r, column=col_j).value)
        if mode == "":
            r += 1
            continue

        seg_start = r
        seg_end = r
        r += 1
        while r <= last_row and norm(ws.cell(row=r, column=col_j).value) == mode:
            seg_end = r
            r += 1

        if mode.lower() == "charge":
            stage_c += 1
            ws.cell(row=seg_start, column=col_v).value = f"cs{stage_c}"
            ws.cell(row=seg_end, column=col_v).value = f"ce{stage_c}"
            fill_row(ws, seg_start, yellow, max_col)
            fill_row(ws, seg_end, yellow, max_col)
        elif mode.lower() == "discharge":
            stage_d += 1
            ws.cell(row=seg_start, column=col_v).value = f"ds{stage_d}"
            ws.cell(row=seg_end, column=col_v).value = f"de{stage_d}"
            fill_row(ws, seg_start, orange, max_col)
            fill_row(ws, seg_end, orange, max_col)

    def mode_label(val):
        if val == 16576:
            return "CC"
        if val == 16704:
            return "CV"
        return ""

    r = first_row
    while r <= last_row:
        val = ws.cell(row=r, column=col_i).value
        label = mode_label(val)
        battery_mode = norm(ws.cell(row=r, column=col_j).value).lower()
        if label == "":
            r += 1
            continue

        seg_start = r
        seg_end = r
        r += 1
        while r <= last_row:
            next_label = mode_label(ws.cell(row=r, column=col_i).value)
            next_battery_mode = norm(ws.cell(row=r, column=col_j).value).lower()
            if next_label != label or next_battery_mode != battery_mode:
                break
            seg_end = r
            r += 1

        ws.cell(row=seg_start, column=col_w).value = f"{label} start"
        ws.cell(row=seg_end, column=col_w).value = f"{label} end"

    for r in range(first_row, last_row + 1):
        ws.cell(row=r, column=col_x).value = f'=OR(V{r}<>"", W{r}<>"")'

    filter_start = get_column_letter(col_v)
    filter_end = get_column_letter(col_x)
    ws.auto_filter.ref = f"{filter_start}{header_row}:{filter_end}{last_row}"
    ws.auto_filter.add_filter_column(col_x - col_v, ["TRUE"])

    wb.save(args.output)


if __name__ == "__main__":
    main()
