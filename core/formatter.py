# -*- coding: utf-8 -*-
"""Căn chuẩn văn bản: giáo án Văn và đề trắc nghiệm Văn (làm trên .docx)."""
import re
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from . import tcvn

BODY_SIZE = 13
TITLE_SIZE = 16

ROMAN = re.compile(r'^[IVX]+\s*[\.\)]')
NUM = re.compile(r'^\d+\s*[\.\)]')
ALPHA = re.compile(r'^[a-dđ]\s*[\.\)]', re.IGNORECASE)
PHAN = re.compile(r'^(PHẦN|Phần)\b')
MC_OPT = re.compile(r'^[A-D][\.\)]\s')  # phương án trắc nghiệm A. B. C. D.


def _set_run(r, size, convert=True):
    if r.text and convert:
        t = r.text
        if tcvn.is_tcvn3(t):
            t = tcvn.convert_text(t)
        t = tcvn.fix_common(tcvn.gentle_fix(t))
        if t != r.text:
            r.text = t
    rpr = r._element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = rpr.makeelement(qn('w:rFonts'), {}); rpr.append(rf)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs'):
        rf.set(qn(a), 'Times New Roman')
    r.font.size = Pt(size)


def _norm(p, align, first=None, hanging=False, sb=0, sa=2, ls=1.3):
    pf = p.paragraph_format
    pf.left_indent = None; pf.right_indent = None
    if hanging:
        pf.left_indent = Cm(0.5); pf.first_line_indent = Cm(-0.5)
    elif first is not None:
        pf.first_line_indent = Cm(first)
    else:
        pf.first_line_indent = None
    pf.line_spacing = ls; pf.space_before = Pt(sb); pf.space_after = Pt(sa)
    if align is not None:
        p.alignment = align


def _is_heading(t):
    return bool(PHAN.match(t) or ROMAN.match(t) or NUM.match(t) or ALPHA.match(t))


def _has_sectpr(p):
    ppr = p._element.find(qn('w:pPr'))
    return ppr is not None and ppr.find(qn('w:sectPr')) is not None


def _page_a4(d):
    for s in d.sections:
        s.page_width = Cm(21); s.page_height = Cm(29.7)
        s.top_margin = Cm(2); s.bottom_margin = Cm(2)
        s.left_margin = Cm(3); s.right_margin = Cm(2)
    try:
        st = d.styles['Normal']
        st.font.name = 'Times New Roman'; st.font.size = Pt(BODY_SIZE)
    except Exception:
        pass


def _convert_tables_headers(d):
    for tbl in d.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        _set_run(r, BODY_SIZE)
                    p.paragraph_format.line_spacing = 1.15
                    p.paragraph_format.space_after = Pt(1)
    for sec in d.sections:
        for hf in (sec.header, sec.footer):
            try:
                for p in hf.paragraphs:
                    for r in p.runs:
                        _set_run(r, BODY_SIZE)
            except Exception:
                pass


def format_giaoan(in_path, out_path):
    d = Document(in_path)
    _page_a4(d)
    body = d.paragraphs
    # khối tiêu đề: tới mục PHẦN/La Mã đầu tiên, tối đa 5 đoạn
    title_end = 0
    for i, p in enumerate(body[:8]):
        t = p.text.strip()
        t = tcvn.convert_text(t) if tcvn.is_tcvn3(t) else t
        if PHAN.match(t) or ROMAN.match(t):
            break
        title_end = i + 1
    title_end = min(title_end, 5)
    remove = []
    for i, p in enumerate(body):
        size = TITLE_SIZE if i < title_end else BODY_SIZE
        for r in p.runs:
            _set_run(r, size)
        t = p.text.strip()
        if not t:
            if not _has_sectpr(p):
                remove.append(p)
            continue
        if i < title_end:
            _norm(p, WD_ALIGN_PARAGRAPH.CENTER, sb=2, sa=4)
            for r in p.runs: r.bold = True
        elif _is_heading(t):
            _norm(p, WD_ALIGN_PARAGRAPH.LEFT, sb=6, sa=2)
            for r in p.runs: r.bold = True
        elif t.startswith('-') or t.startswith('+'):
            _norm(p, WD_ALIGN_PARAGRAPH.JUSTIFY, hanging=True)
        else:
            _norm(p, WD_ALIGN_PARAGRAPH.JUSTIFY, first=0.5)
    _convert_tables_headers(d)
    for p in remove:
        p._element.getparent().remove(p._element)
    d.save(out_path)
    return out_path


def format_tracnghiem(in_path, out_path):
    """Đề trắc nghiệm Văn: căn đều phương án A/B/C/D, dồn in tiết kiệm giấy."""
    d = Document(in_path)
    _page_a4(d)
    remove = []
    for p in d.paragraphs:
        for r in p.runs:
            _set_run(r, BODY_SIZE)
        t = p.text.strip()
        if not t:
            if not _has_sectpr(p):
                remove.append(p)
            continue
        if MC_OPT.match(t):
            # phương án: thụt nhẹ, sát dòng, cùng cỡ
            _norm(p, WD_ALIGN_PARAGRAPH.LEFT, first=0.0, sb=0, sa=0, ls=1.15)
        elif re.match(r'^(Câu|CÂU)\s*\d+', t):
            _norm(p, WD_ALIGN_PARAGRAPH.JUSTIFY, sb=4, sa=1, ls=1.15)
            for r in p.runs: r.bold = True
        else:
            _norm(p, WD_ALIGN_PARAGRAPH.JUSTIFY, sb=0, sa=1, ls=1.15)
    _convert_tables_headers(d)
    for p in remove:
        p._element.getparent().remove(p._element)
    d.save(out_path)
    return out_path
