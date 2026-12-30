# -*- coding: utf-8 -*-
"""Giảm dung lượng .docx/.xlsx: nén lại ảnh nhúng + nén zip tối đa, không mở file."""
import io, os, shutil, zipfile
from PIL import Image

IMG_EXT = ('.png', '.jpg', '.jpeg', '.bmp', '.gif', '.tiff')


def _recompress_image(data, name, max_px=1600, jpeg_quality=72):
    try:
        im = Image.open(io.BytesIO(data))
        im.load()
    except Exception:
        return None
    # thu nhỏ nếu quá lớn
    w, h = im.size
    scale = min(1.0, max_px / max(w, h))
    if scale < 1.0:
        im = im.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.LANCZOS)
    out = io.BytesIO()
    has_alpha = im.mode in ('RGBA', 'LA') or (im.mode == 'P' and 'transparency' in im.info)
    if has_alpha:
        im.convert('RGBA').save(out, format='PNG', optimize=True)
        ext = '.png'
    else:
        im.convert('RGB').save(out, format='JPEG', quality=jpeg_quality, optimize=True)
        ext = '.jpg'
    return out.getvalue(), ext


def shrink_office(in_path, out_path, max_px=1600, jpeg_quality=72):
    """Trả về (dung lượng cũ, mới) theo byte."""
    old = os.path.getsize(in_path)
    with zipfile.ZipFile(in_path, 'r') as zin:
        items = zin.infolist()
        data = {it.filename: zin.read(it.filename) for it in items}
    for name in list(data.keys()):
        low = name.lower()
        if ('media/' in low or low.startswith('word/media') or low.startswith('xl/media')) \
                and low.endswith(IMG_EXT):
            res = _recompress_image(data[name], name, max_px, jpeg_quality)
            if res and len(res[0]) < len(data[name]):
                data[name] = res[0]  # giữ nguyên tên file để không vỡ tham chiếu
        # bỏ thumbnail xem trước (không cần thiết)
        if low == 'docprops/thumbnail.jpeg' or low == 'docprops/thumbnail.wmf':
            data.pop(name, None)
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED, compresslevel=9) as zout:
        # [Content_Types].xml phải ở đầu
        order = sorted(data.keys(), key=lambda n: (n != '[Content_Types].xml', n))
        for name in order:
            zout.writestr(name, data[name])
    return old, os.path.getsize(out_path)
