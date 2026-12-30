# -*- coding: utf-8 -*-
"""Đọc/ghi Word. Gồm bộ đọc .doc thuần Python (piece table) không cần Office."""
import struct
import olefile
from docx import Document
from docx.shared import Pt, Cm
from . import tcvn


# ---------- .doc (binary, Word 97-2003) ----------
def _read_pieces(path):
    """Trả về list (is_compressed, text) theo piece table của file .doc."""
    ole = olefile.OleFileIO(path)
    wd = ole.openstream('WordDocument').read()
    flags = struct.unpack_from('<H', wd, 0x0A)[0]
    which = (flags >> 9) & 1
    fcClx, lcbClx = struct.unpack_from('<ii', wd, 0x1A2)
    tbl = ole.openstream('1Table' if which else '0Table').read()
    ole.close()
    clx = tbl[fcClx:fcClx + lcbClx]
    i, plc = 0, None
    while i < len(clx):
        if clx[i] == 0x01:
            cb = struct.unpack_from('<H', clx, i + 1)[0]; i += 3 + cb
        elif clx[i] == 0x02:
            lcb = struct.unpack_from('<I', clx, i + 1)[0]; plc = clx[i + 5:i + 5 + lcb]; break
        else:
            break
    if plc is None:
        raise ValueError("Không đọc được piece table (.doc)")
    n = (len(plc) - 4) // 12
    cps = [struct.unpack_from('<i', plc, k * 4)[0] for k in range(n + 1)]
    out = []
    for k in range(n):
        cnt = cps[k + 1] - cps[k]
        fc = struct.unpack_from('<I', plc, (n + 1) * 4 + k * 8 + 2)[0]
        comp = (fc & 0x40000000) != 0
        off = fc & 0x3FFFFFFF
        if comp:
            off //= 2
            s = wd[off:off + cnt].decode('cp1252', 'replace')
        else:
            s = wd[off:off + cnt * 2].decode('utf-16-le', 'replace')
        out.append((comp, s))
    return out


def _clean(s):
    """Bỏ ký tự điều khiển (field code, NULL...) nhưng giữ \\t và xuống đoạn."""
    out = []
    for ch in s:
        o = ord(ch)
        if ch in ('\t', '\r'):
            out.append(ch)
        elif o >= 0x20 and o != 0x7F:
            out.append(ch)
        elif ch in ('\x0b', '\x0c'):
            out.append('\r')      # ngắt dòng/trang -> đoạn mới
        # các ký tự điều khiển khác: bỏ
    return ''.join(out)


import re as _re
from . import vnsyllable
_TOKEN = _re.compile(r'\S+')
_STRIP = '.,:;()[]{}"“”\'`–-…!?/\\*'


# Từ Unicode phổ biến mà convert_text sẽ biến thành một từ hợp lệ KHÁC
# (vd có->cú, cá->cỏ, nó->nú) -> cần giữ nguyên dù đứng trong đoạn TCVN3.
_PROTECT = set("""
có cò nó nò đó bó bò lá cá má bé bò tó ló só vó họ
có nó có là và của cho""".split())


def _convert_tcvn_paragraph(text):
    """Chuyển 1 đoạn đã xác định là TCVN3, quyết định theo TỪNG TỪ:
    - không đổi gì nếu convert không thay đổi;
    - nếu từ có marker rõ -> chuyển;
    - nếu chuyển ra một âm tiết hợp lệ -> chuyển (ưu tiên, vì đoạn là TCVN3),
      trừ danh sách từ Unicode phổ biến dễ trùng (_PROTECT);
    - nếu chuyển ra chữ vô nghĩa -> giữ nguyên (bảo vệ 'câu','các'...)."""
    def repl(m):
        tok = m.group(0)
        conv = tcvn.convert_text(tok)
        if conv == tok:
            return tok
        if tcvn.is_tcvn3(tok):
            return conv
        core = tok.strip(_STRIP).lower()
        if core in _PROTECT:
            return tok
        convcore = conv.strip(_STRIP)
        if convcore and vnsyllable.is_valid_syllable(convcore):
            return conv
        return tok
    text = _TOKEN.sub(repl, text)
    return tcvn.fix_common(tcvn.gentle_fix(text))


def doc_to_paragraphs(path, convert_tcvn=True):
    """Đọc .doc -> danh sách đoạn văn Unicode (đã chuyển mã nếu convert_tcvn).
    Chuyển mã ở mức TỪNG ĐOẠN: mỗi đoạn trong .doc gần như thuần một kiểu mã,
    nên chỉ đổi đoạn nào là TCVN3, giữ nguyên đoạn đã Unicode."""
    raw = ''.join(s.replace('\x07', '\t') for _comp, s in _read_pieces(path))
    text = _clean(raw)
    paras = []
    for p in text.split('\r'):
        p = p.strip('\n\t ')
        if convert_tcvn:
            if tcvn.is_tcvn3(p):
                p = _convert_tcvn_paragraph(p)   # đoạn TCVN3: đổi, bảo vệ từ đã đúng
            else:
                p = tcvn.fix_common(tcvn.gentle_fix(p))
        paras.append(p.strip())
    return paras


def doc_to_docx(path, out_path, convert_tcvn=True):
    """Dựng .docx sạch (chỉ nội dung chữ) từ .doc cũ."""
    paras = doc_to_paragraphs(path, convert_tcvn=convert_tcvn)
    d = Document()
    st = d.styles['Normal']
    st.font.name = 'Times New Roman'; st.font.size = Pt(13)
    for s in d.sections:
        s.page_width = Cm(21); s.page_height = Cm(29.7)
        s.top_margin = Cm(2); s.bottom_margin = Cm(2)
        s.left_margin = Cm(3); s.right_margin = Cm(2)
    for line in paras:
        d.add_paragraph(line)
    d.save(out_path)
    return out_path


# ---------- .docx (zip/xml) ----------
def convert_docx_tcvn(in_path, out_path):
    """Chuyển mã TCVN3 -> Unicode trong file .docx, giữ nguyên định dạng."""
    d = Document(in_path)
    def fix_runs(paras):
        for p in paras:
            for r in p.runs:
                t = r.text
                if not t:
                    continue
                if tcvn.is_tcvn3(t):
                    t = tcvn.convert_text(t)
                t = tcvn.fix_common(tcvn.gentle_fix(t))
                if t != r.text:
                    r.text = t
    fix_runs(d.paragraphs)
    for tbl in d.tables:
        for row in tbl.rows:
            for cell in row.cells:
                fix_runs(cell.paragraphs)
    for sec in d.sections:
        for hf in (sec.header, sec.footer):
            try:
                fix_runs(hf.paragraphs)
            except Exception:
                pass
    d.save(out_path)
    return out_path
