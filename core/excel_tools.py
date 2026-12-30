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
    """Nhân chiều cao dòng hiện tại với hệ số (mặc định 1.1, giống macro cũ),
    ĐỒNG THỜI nới thêm cho ô GỘP nhiều cột có bật xuống dòng để chữ không bị
    in thiếu (điểm macro cũ làm chưa được). Dòng thường chỉ ~ ×hệ số."""
    wb = openpyxl.load_workbook(in_path)
    for ws in wb.worksheets:
        merged = _merged_map(ws)
        widths = {}
        for col, dim in ws.column_dimensions.items():
            if dim.width:
                widths[column_index_from_string(col)] = dim.width
        default_h = ws.sheet_format.defaultRowHeight or 15.0

        def colw(ci):
            return widths.get(ci, DEFAULT_COL_WIDTH)

        for row in ws.iter_rows():
            rd = ws.row_dimensions[row[0].row]
            cur = rd.height if rd.height else default_h
            need = cur  # bắt đầu từ chiều cao hiện có
            for cell in row:
                if cell.value is None:
                    continue
                wrap = bool(cell.alignment and cell.alignment.wrap_text)
                r, c = cell.row, cell.column
                is_merged = (r, c) in merged
                # chỉ nới cho ô có bật "wrap text" (thường là ô gộp chứa đoạn dài)
                if not wrap:
                    continue
                text = str(cell.value)
                fsz = (cell.font.size or DEFAULT_FONT) if cell.font else DEFAULT_FONT
                if is_merged:
                    _nc, nrows, mc, xc = merged[(r, c)]
                    avail = sum(colw(ci) for ci in range(mc, xc + 1))
                else:
                    avail = colw(c); nrows = 1
                cpl = max(1, int(avail * 11.0 / max(fsz, 1)))
                lines = sum(max(1, math.ceil(len(seg) / cpl)) for seg in text.split('\n'))
                lines = math.ceil(lines / nrows)
                per_line = fsz * 1.45          # chiều cao 1 dòng chữ (pt)
                need = max(need, lines * per_line + 2)
            rd.height = round(need * factor, 1)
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
