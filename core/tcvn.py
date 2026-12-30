# -*- coding: utf-8 -*-
"""TCVN3 (ABC) -> Unicode converter, per-run, with safe detection."""

TCVN3TAB = "µ¸¶·¹¨»¾¼½Æ©ÇÊÈÉË®ÌÐÎÏÑªÒÕÓÔÖ×ÝØÜÞßãáâä«åèæçé¬êíëìîïóñòô-õøö÷ùúýûüþ¡¢§£¤¥¦"
UNICODETAB = "àáảãạăằắẳẵặâầấẩẫậđèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵĂÂĐÊÔƠƯ"

# Build map; drop the ASCII hyphen key so we never corrupt real hyphens.
MAP = {}
for s, u in zip(TCVN3TAB, UNICODETAB):
    if s == '-':
        continue
    MAP[s] = u

# Standalone u-horn (ư) is TCVN3 byte 0xAD (soft hyphen). Word/LibreOffice
# drops it on .doc->.docx conversion, so we pre-substitute it with '~' in the
# raw .doc stream and map the placeholder (and the raw byte) back to 'ư'.
MAP['~'] = 'ư'
MAP['\u00ad'] = 'ư'
# Standalone o-horn (ơ) is TCVN3 byte 0xBF ('¿' in cp1252); it usually survives.
MAP['\u00bf'] = 'ơ'

# Uppercase .VnTimeH variants seen in this corpus (LibreOffice cp1252 decode).
MAP['Ṿ'] = 'ậ'   # U+1E7E, appears for 'ậ' in caps words (thuật, luật, Lập)
MAP['Ỵ'] = 'ậ'

# Unambiguous TCVN3 markers: characters that never occur in correct
# Vietnamese Unicode text. Presence of any => the run is TCVN3-encoded.
# Base set + CP1252 chars that are simply not Vietnamese letters (diaeresis
# family, cedilla, currency/section symbols, etc.) so caps/mixed runs are caught
# without touching genuine Unicode words (which only use à á â ã è é ê ì í ò ó
# ô õ ù ú ý and their uppercase, none of which are listed here).
MARKERS = set("®¬÷×µ¶·¸¹¨ª«»¾¼½§æø"
              "ÄËÏÖÜäëïöüÇçÑñÅåØßÆÐðÞþ¤¡¢£¥¦©¯°±²³º¿~")

# Vietnamese lowercase letters (for "mid-word" context detection).
_LOW = set("abcdefghijklmnopqrstuvwxyz"
           "àáâãèéêìíòóôõùúýăđơư"
           "ạảấầẩẫậắằẳẵặẹẻẽếềểễệỉịọỏốồổỗộớờởỡợụủứừửữựỳỵỷỹ")

def gentle_fix(text: str) -> str:
    """Fix isolated non-Vietnamese garble chars WITHOUT touching valid letters.
    Safe to run on any run (Unicode or already-converted)."""
    out = []
    for i, ch in enumerate(text):
        if ch in ('Ṿ', 'Ỵ'):
            out.append('ậ'); continue          # .VnTimeH cap for 'ậ'
        if ch == 'î':
            out.append('ợ'); continue          # i-circumflex: never valid VN
        if ch == 'Ò':                           # valid only in ALL-CAPS; isolated => garble
            prev = text[i-1] if i > 0 else ''
            nxt = text[i+1] if i+1 < len(text) else ''
            # fire when mid/after a lowercase letter, or when it stands alone in
            # its run (common after run-splitting, e.g. 'v' | 'Ò' | ' H')
            if prev in _LOW or (prev in ('', ' ') and nxt not in _LOW.union(set('ABCDEFGHIJKLMNOPQRSTUVWXYZ'))):
                out.append('ề'); continue
        out.append(ch)
    return ''.join(out)

def is_tcvn3(text: str) -> bool:
    return any(c in MARKERS for c in text)

def convert_text(text: str) -> str:
    return ''.join(MAP.get(c, c) for c in text)

# Whole-word fixes for tokens that are never valid Vietnamese words — typically
# the "ươ" family typed in Unicode with the ư dropped (no byte left to recover),
# plus a few leftover ambiguous caps. Safe because each key is a non-word.
import re as _re
_POSTFIX = {
    "đợc":"được","phơng":"phương","chơng":"chương","hơng":"hương",
    "trơng":"trương","dỡng":"dưỡng","trờng":"trường","ngời":"người",
    "nớc":"nước","trớc":"trước","bớc":"bước","đờng":"đường","thờng":"thường",
    "lơng":"lương","tơng":"tương","vơng":"vương","cơng":"cương","nơng":"nương",
    "gơng":"gương","ngợc":"ngược","lợng":"lượng","tợng":"tượng","hớng":"hướng",
    "xơng":"xương","thơng":"thương","nhng":"nhưng","sớng":"sướng","đơc":"được",
    "néi":"nội",
}
def _apply_case(src, repl):
    if src[:1].isupper():
        return repl[:1].upper()+repl[1:]
    return repl
_PAT = _re.compile(r'\b(' + '|'.join(_re.escape(k) for k in _POSTFIX) + r')\b', _re.IGNORECASE)
def fix_common(text: str) -> str:
    return _PAT.sub(lambda m: _apply_case(m.group(0), _POSTFIX[m.group(0).lower()]), text)

if __name__ == "__main__":
    print("map size:", len(MAP), "| TCVN3TAB", len(TCVN3TAB), "UNICODETAB", len(UNICODETAB))
