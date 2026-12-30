# -*- coding: utf-8 -*-
"""Word: chuyển đánh số tự động (auto numbering) sang đánh số thủ công (gõ sẵn)."""
from docx import Document
from docx.oxml.ns import qn


def auto_to_manual_numbering(in_path, out_path, sep='. '):
    """Thay số danh sách tự động bằng số gõ cứng ở đầu đoạn, rồi bỏ numPr.
    Số thứ tự được đánh lại tuần tự theo từng (numId, cấp). Dạng số thập phân."""
    d = Document(in_path)
    counters = {}
    changed = 0
    for p in d.paragraphs:
        ppr = p._element.find(qn('w:pPr'))
        if ppr is None:
            continue
        numpr = ppr.find(qn('w:numPr'))
        if numpr is None:
            continue
        ilvl_el = numpr.find(qn('w:ilvl'))
        numid_el = numpr.find(qn('w:numId'))
        ilvl = int(ilvl_el.get(qn('w:val'))) if ilvl_el is not None else 0
        numid = int(numid_el.get(qn('w:val'))) if numid_el is not None else 0
        key = (numid, ilvl)
        counters[key] = counters.get(key, 0) + 1
        # reset các cấp sâu hơn
        for k in list(counters):
            if k[0] == numid and k[1] > ilvl:
                counters[k] = 0
        label = f"{counters[key]}{sep}"
        # chèn số vào run đầu (hoặc tạo run mới)
        if p.runs:
            p.runs[0].text = label + p.runs[0].text
        else:
            p.add_run(label)
        # xóa numPr -> hết đánh số tự động
        ppr.remove(numpr)
        changed += 1
    d.save(out_path)
    return changed
