"""Half-width → full-width table for the native JIS and DBCS (the XL_KANA data block).

A port of library/_helpers/widen.js: ASCII ! to ~ → U+FF01-FF5E, space → U+3000, half-width
katakana U+FF61-FF9F → full-width, a following voiced (ﾞ) or semi-voiced (ﾟ) mark merged into
the kana where one exists (ｶﾞ → ガ, ﾊﾟ → パ, ｳﾞ → ヴ); every other character unchanged.

The formula applies the rows in order with SUBSTITUTE. That is exactly widen_: the two-character
rows (kana + mark) come first and cannot overlap (a mark never starts a row), and no output
character is the input of a later row, so nothing is converted twice.
"""

HALF_KANA = ("。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノ"
             "ハヒフヘホマミムメモヤユヨラリルレロワン゛゜")
VOICED, SEMI = "ﾞ", "ﾟ"


def voiceable(k):
    """widen.js voiceable_: カ-ト (every other code point, plus ツテト), ハ-ホ, and ウ → ヴ."""
    if k == 0x30A6:
        return True
    if 0x30AB <= k <= 0x30C8:
        return k in (0x30C4, 0x30C6, 0x30C8) or (k <= 0x30C1 and (k - 0x30AB) % 2 == 0)
    return 0x30CF <= k <= 0x30DB and (k - 0x30CF) % 3 == 0


def kana_rows():
    """[[half-width, full-width]]: kana + mark pairs, then single kana, then ASCII and space."""
    pairs, singles = [], []
    for i, full in enumerate(HALF_KANA):
        half, k = chr(0xFF61 + i), ord(full)
        if voiceable(k):
            pairs.append([half + VOICED, chr(0x30F4 if k == 0x30A6 else k + 1)])
        if 0x30CF <= k <= 0x30DB and (k - 0x30CF) % 3 == 0:
            pairs.append([half + SEMI, chr(k + 2)])
        singles.append([half, full])
    ascii_ = [[" ", "　"]] + [[chr(c), chr(c + 0xFEE0)] for c in range(0x21, 0x7F)]
    return pairs + singles + ascii_


def widen(s):
    """widen.js widen_, for the tests."""
    out, i = [], 0
    while i < len(s):
        c = ord(s[i])
        nxt = s[i + 1] if i + 1 < len(s) else ""
        if c == 0x20:
            out.append("　")
        elif 0x21 <= c <= 0x7E:
            out.append(chr(c + 0xFEE0))
        elif 0xFF61 <= c <= 0xFF9F:
            k = ord(HALF_KANA[c - 0xFF61])
            if nxt == VOICED and voiceable(k):
                out.append(chr(0x30F4 if k == 0x30A6 else k + 1))
                i += 1
            elif nxt == SEMI and 0x30CF <= k <= 0x30DB and (k - 0x30CF) % 3 == 0:
                out.append(chr(k + 2))
                i += 1
            else:
                out.append(chr(k))
        else:
            out.append(s[i])
        i += 1
    return "".join(out)
