# -*- coding: utf-8 -*-
"""Sinh tập âm tiết tiếng Việt hợp lệ (để phân biệt chữ đúng với chữ lỗi mã)."""

ONSETS = ['', 'b','c','ch','d','đ','g','gh','gi','h','k','kh','l','m','n','ng',
          'ngh','nh','p','ph','qu','r','s','t','th','tr','v','x']

# vần (chưa dấu). Danh sách rộng, bao các vần phổ biến trong tiếng Việt.
RIMES = """
a ac ach ai am an ang anh ao ap at au ay
ăc ăm ăn ăng ăp ăt
â âc âm ân âng âp ât âu ây
e ec em en eng eo ep et
ê êch êm ên ênh êp êt êu
i ia ich iêc iêm iên iêng iêp iêt iêu im in inh ip it iu
o oa oac oach oai oam oan oang oanh oao oap oat oay oăc oăm oăn oăng oăt
oc oe oen oeo oet oi om on ong op ot
ô ôc ôi ôm ôn ông ôp ôt
ơ ơi ơm ơn ơp ơt
u ua uân uâng uât uây uc uê uêch uên uênh ui um un ung uôc uôi uôm uôn uông
uôt up ut uy uya uych uyên uyêt uyn uynh uyp uyt uyu uơ
ư ưa ưc ưi ưng ươc ươi ươm ươn ương ươp ươt ưt ưu
y yêm yên yêng yêt yêu
""".split()

TONE_MAP = {
    'a':'aàáảãạ','ă':'ăằắẳẵặ','â':'âầấẩẫậ',
    'e':'eèéẻẽẹ','ê':'êềếểễệ',
    'i':'iìíỉĩị','o':'oòóỏõọ','ô':'ôồốổỗộ','ơ':'ơờớởỡợ',
    'u':'uùúủũụ','ư':'ưừứửữự','y':'yỳýỷỹỵ',
}
# nguyên âm mang dấu trong mỗi vần (ký tự đầu tiên là nguyên âm chính đơn giản hoá)


_STOP_CODA = ('c', 'ch', 'p', 't')
_VOWELS = set('aăâeêioôơuưy')
_MARKED = set('ăâêôơư')          # nguyên âm đã có dấu phụ -> ưu tiên mang dấu thanh


def _main_index(rime, vowels):
    # 1) nguyên âm có dấu phụ (â ê ô ơ ư ă) mang dấu thanh; nếu có 2 (vd ươ)
    #    thì đặt vào cái sau (ư-ơ -> ơ): ược, người, hướng
    marked = [i for i in vowels if rime[i] in _MARKED]
    if marked:
        return marked[-1]
    # 2) có phụ âm cuối -> nguyên âm cuối cùng của cụm
    if rime[-1] not in _VOWELS:
        return vowels[-1]
    # 3) vần mở
    if len(vowels) == 1:
        return vowels[0]
    a, b = vowels[0], vowels[1]
    if rime[a] == 'o' and rime[b] in 'aeă':   # oa, oe, oă -> nguyên âm sau
        return b
    if rime[a] == 'u' and rime[b] == 'y':     # uy -> y
        return b
    return a                                   # còn lại (ai, ao, ua, ia...) -> trước


def _tone_variants(rime):
    """Sinh biến thể dấu cho 1 vần, đặt dấu đúng nguyên âm chính. Vần có coda
    tắc (c/ch/p/t) chỉ nhận sắc hoặc nặng (quy tắc chính tả tiếng Việt)."""
    vowels = [i for i, c in enumerate(rime) if c in _VOWELS]
    if not vowels:
        return {rime}
    main = _main_index(rime, vowels)
    base = rime[main]
    toneset = TONE_MAP.get(base, base)
    if rime.endswith(_STOP_CODA):
        toneset = ''.join(toneset[i] for i in (2, 5) if i < len(toneset))
    return {rime[:main] + t + rime[main+1:] for t in toneset}


def build_syllables():
    rimes = set()
    for r in RIMES:
        rimes |= _tone_variants(r)
    s = set()
    for o in ONSETS:
        for r in rimes:
            s.add(o + r)
    return s


SYLLABLES = build_syllables()


def is_valid_syllable(w):
    return w.lower() in SYLLABLES


if __name__ == "__main__":
    print("tổng âm tiết:", len(SYLLABLES))
    for t in ["câu","các","mục","một","số","có","lớp","kiến","được","chương",
              "môc","mét","sè","kiõn","thêm","môn","hưng","yên","nghiêng","việt"]:
        print(f"  {t}: {is_valid_syllable(t)}")
