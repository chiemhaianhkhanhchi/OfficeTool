# -*- coding: utf-8 -*-
"""Tìm & thay thế hàng loạt trong .docx và .xlsx."""
from docx import Document
import openpyxl


def _repl(text, find, repl, case):
    if case:
        return text.replace(find, repl), text.count(find)
    # không phân biệt hoa thường
    import re
    pat = re.compile(re.escape(find), re.IGNORECASE)
    return pat.subn(repl, text)[::-1] if False else (pat.sub(repl, text), len(pat.findall(text)))


def replace_docx(in_path, out_path, find, repl, case=True):
    d = Document(in_path)
    n = 0
    def do(paras):
        nonlocal n
        for p in paras:
            for r in p.runs:
                if r.text and find in (r.text if case else r.text):
                    pass
            # gộp theo đoạn để bắt chuỗi nằm giữa nhiều run
            full = p.text
            new, cnt = _repl(full, find, repl, case)
            if cnt and new != full:
                # ghi lại: dồn vào run đầu, xóa các run sau (mất định dạng cục bộ trong đoạn có thay)
                if p.runs:
                    p.runs[0].text = new
                    for r in p.runs[1:]:
                        r.text = ''
                n += cnt
    do(d.paragraphs)
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                do(c.paragraphs)
    d.save(out_path)
    return n


def replace_xlsx(in_path, out_path, find, repl, case=True):
    wb = openpyxl.load_workbook(in_path)
    n = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    new, cnt = _repl(cell.value, find, repl, case)
                    if cnt:
                        cell.value = new; n += cnt
    wb.save(out_path)
    return n
