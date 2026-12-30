# -*- coding: utf-8 -*-
"""Excel: tự giãn chiều cao dòng (xử lý cả ô gộp) + khóa/gỡ mật khẩu Sheet hàng loạt."""
import math
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string, range_boundaries

DEFAULT_COL_WIDTH = 8.43   # ký tự
DEFAULT_FONT = 11          # pt


def _merged_map(ws):
    """Map ô-gốc -> (số cột gộp, số dòng gộp) cho các vùng gộp."""
    m = {}
    for rng in ws.merged_cells.ranges:
        min_c, min_r, max_c, max_r = range_boundaries(str(rng))
        m[(min_r, min_c)] = (max_c - min_c + 1, max_r - min_r + 1, min_c, max_c)
    return m


def autofit_rows(in_path, out_path, factor=1.1):
    """Đặt chiều cao dòng tự động, cộng thêm hệ số (mặc định 1.1 như macro cũ),
    tính đủ cho ô gộp nhiều cột (chữ không bị in thiếu)."""
    wb = openpyxl.load_workbook(in_path)
    for ws in wb.worksheets:
        merged = _merged_map(ws)
        # bề rộng cột (ký tự)
        widths = {}
        for col, dim in ws.column_dimensions.items():
            if dim.width:
                widths[column_index_from_string(col)] = dim.width
        def colw(ci):
            return widths.get(ci, DEFAULT_COL_WIDTH)
        for row in ws.iter_rows():
            max_lines = 1
            for cell in row:
                if cell.value is None:
                    continue
                r, c = cell.row, cell.column
                text = str(cell.value)
                fsz = (cell.font.size or DEFAULT_FONT) if cell.font else DEFAULT_FONT
                # bề rộng khả dụng (ký tự) — cộng dồn nếu là ô gộp
                if (r, c) in merged:
                    ncols, nrows, mc, xc = merged[(r, c)]
                    avail = sum(colw(ci) for ci in range(mc, xc + 1))
                    span_rows = nrows
                else:
                    avail = colw(c)
                    span_rows = 1
                avail = max(avail, 1)
                # số ký tự vừa một dòng (xấp xỉ theo bề rộng cột kiểu Excel)
                cpl = max(1, int(avail * (11.0 / max(fsz, 1)) * 1.0))
                lines = 0
                for seg in text.split('\n'):
                    lines += max(1, math.ceil(len(seg) / cpl))
                # nếu gộp nhiều dòng thì chia bớt
                lines_per_row = math.ceil(lines / span_rows)
                max_lines = max(max_lines, lines_per_row)
            # chiều cao 1 dòng chữ ~ fontsize*1.3 pt
            base = DEFAULT_FONT * 1.3
            height = max_lines * base * factor
            ws.row_dimensions[row[0].row].height = round(height, 1)
    wb.save(out_path)
    return out_path


def protect_sheets(in_path, out_path, password):
    wb = openpyxl.load_workbook(in_path)
    for ws in wb.worksheets:
        ws.protection.set_password(password)
        ws.protection.sheet = True
        ws.protection.enable()
    wb.save(out_path)
    return out_path


def unprotect_sheets(in_path, out_path):
    """Gỡ bảo vệ Sheet (không phải mật khẩu mở file)."""
    wb = openpyxl.load_workbook(in_path)
    for ws in wb.worksheets:
        ws.protection.sheet = False
        ws.protection.disable()
        try:
            ws.protection.password = None
        except Exception:
            pass
    wb.save(out_path)
    return out_path
