"""Build a Latin-only fallback from OFL Cabin with measured Word advances.

Use fonttools 4.69.1 with ofl/cabin from the pinned Google Fonts revision.
Run python scripts/build-studio-humanist.py <input-dir> src/assets/fonts.
No commercial font is an input.
"""
import argparse
import hashlib
from pathlib import Path
import unicodedata

from fontTools import subset
from fontTools.pens.recordingPen import DecomposingRecordingPen
from fontTools.pens.transformPen import TransformPen
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.ttLib import TTFont
from fontTools.varLib.instancer import instantiateVariableFont

REVISION = "47d54ca1ebb14fd864695f1d39dc734f39017c33"
FILES = {
    "Cabin[wdth,wght].ttf": "a16576e6cec01cf994c46838ed1c17ffdb62cf6da8430edfbcb011f57dd62457",
    "Cabin-Italic[wdth,wght].ttf": "f033cc4391bdcbb674169c997e3cafbf3417b1fd790a1d9bd31eafa0ca8afea4",
    "OFL.txt": "965bf33673aec648a3b399185639e502b58e52693d004fc03f6bbdf21b1a0094",
}
# 1/1000 em. Median printed advances observed in Word for the web for
# the public practice files 02-tables and 04-nested. Missing characters
# keep Cabin's own advances. No PDF font programs or outlines are used.
WIDTHS = {
    "GillSansMT": {
        "0": 500,
        "1": 500,
        "2": 500,
        "3": 500,
        "4": 500,
        "5": 500,
        "6": 500,
        "7": 500,
        "8": 500,
        "9": 500,
        " ": 278,
        "!": 271,
        "#": 584,
        "$": 542,
        "%": 676,
        "'": 188,
        "(": 323,
        ")": 323,
        ",": 219,
        "-": 323,
        ".": 219,
        "/": 281,
        ":": 219,
        ";": 229,
        "?": 333,
        "@": 1010,
        "A": 667,
        "B": 563,
        "C": 708,
        "D": 750,
        "E": 500,
        "F": 469,
        "G": 740,
        "H": 729,
        "I": 250,
        "J": 250,
        "K": 656,
        "L": 490,
        "M": 781,
        "N": 781,
        "O": 823,
        "P": 510,
        "Q": 823,
        "R": 604,
        "S": 458,
        "T": 604,
        "U": 708,
        "V": 604,
        "W": 1042,
        "Y": 604,
        "a": 427,
        "b": 500,
        "c": 438,
        "d": 510,
        "e": 479,
        "f": 250,
        "g": 427,
        "h": 500,
        "i": 219,
        "j": 219,
        "k": 479,
        "l": 219,
        "m": 771,
        "n": 500,
        "o": 552,
        "p": 500,
        "q": 500,
        "r": 396,
        "s": 385,
        "t": 333,
        "u": 500,
        "v": 438,
        "w": 719,
        "x": 500,
        "y": 438,
        "z": 417,
        "’": 219
    },
    "GillSansMT-Bold": {
        "1": 552,
        "2": 552,
        "3": 552,
        "4": 552,
        "6": 552,
        "7": 552,
        "9": 552,
        " ": 278,
        "$": 542,
        ",": 271,
        ".": 271,
        ":": 271,
        "D": 802,
        "F": 604,
        "I": 333,
        "M": 885,
        "P": 656,
        "R": 677,
        "S": 604,
        "T": 719,
        "a": 531,
        "c": 500,
        "d": 583,
        "e": 552,
        "f": 302,
        "g": 542,
        "h": 583,
        "i": 271,
        "k": 552,
        "l": 271,
        "m": 958,
        "n": 583,
        "o": 594,
        "p": 583,
        "r": 448,
        "s": 427,
        "t": 406,
        "u": 583,
        "v": 510,
        "y": 510
    },
    "GillSansMT-Italic": {
        " ": 278,
        "?": 354,
        "C": 552,
        "D": 656,
        "I": 240,
        "O": 656,
        "P": 448,
        "W": 927,
        "a": 469,
        "c": 385,
        "d": 469,
        "e": 438,
        "g": 427,
        "h": 469,
        "i": 188,
        "k": 458,
        "l": 188,
        "m": 740,
        "n": 469,
        "o": 448,
        "p": 490,
        "r": 313,
        "s": 354,
        "t": 281,
        "u": 469,
        "v": 375,
        "y": 375
    }
}


def build(src, out, bold, italic):
    cut = ("Bold" if bold else "") + ("Italic" if italic else "") or "Regular"
    widths = WIDTHS.get("GillSansMT" + ("-" + cut if cut != "Regular" else ""), {})
    file = "Cabin" + ("-Italic" if italic else "") + "[wdth,wght].ttf"
    font = TTFont(src / file, recalcTimestamp=False)
    instantiateVariableFont(font, {"wdth": 93, "wght": 700 if bold else 400}, inplace=True)
    opts = subset.Options()
    opts.hinting = False
    opts.layout_features = []
    opts.name_IDs = ["*"]
    opts.name_languages = ["*"]
    opts.drop_tables += ["DSIG", "STAT", "GPOS", "GDEF", "GSUB", "kern"]
    sub = subset.Subsetter(options=opts)
    sub.populate(unicodes=[*range(0x20, 0x250), *range(0x2000, 0x2070), 0x20ac])
    sub.subset(font)
    em = font["head"].unitsPerEm
    letters = {g: chr(u) for u, g in sorted(font.getBestCmap().items(), reverse=True)}
    glyphs = font.getGlyphSet()
    outlines = {}
    for name in font.getGlyphOrder():
        original, _ = font["hmtx"][name]
        if not original:
            continue
        ch = letters.get(name, "")
        base = unicodedata.normalize("NFD", ch)[:1]
        if ch == "\xa0":
            base = " "
        if base.isascii() and base.isdigit() and "0" not in widths and "1" in widths:
            base = "1"
        width = widths.get(ch, widths.get(base))
        target = round(em * width / 1000) if width else original
        scale = target / original
        # Bound optical widening on narrow glyphs such as the digit one.
        sx = min(scale, 1.13)
        dx = (target - original * sx) / 2
        pen = DecomposingRecordingPen(glyphs)
        glyphs[name].draw(pen)
        drawn = TTGlyphPen(None)
        pen.replay(TransformPen(drawn, (sx, 0, 0, 0.96, dx, 0)))
        shape = drawn.glyph()
        shape.recalcBounds(font["glyf"])
        outlines[name] = shape, (target, shape.xMin if shape.numberOfContours else 0)
    for name, (shape, metrics) in outlines.items():
        font["glyf"][name] = shape
        font["hmtx"][name] = metrics

    # Keep the original copyright and license. Give the fork its own names.
    family = "Studio Humanist"
    label = "Bold Italic" if cut == "BoldItalic" else cut
    ps = family.replace(" ", "") + "-" + cut
    names = font["name"]
    names.names = [r for r in names.names if r.nameID in (0, 13, 14)]
    for key, value in {1: family, 2: label, 3: "1.000;" + ps, 4: family + " " + label,
                       5: "Version 1.000", 6: ps, 10: "Derived from Cabin. Modified spacing for Word Studio."}.items():
        names.setName(value, key, 3, 1, 0x409)
    asc, desc = round(em * 1903 / 2048), round(em * 472 / 2048)
    hhea, os2 = font["hhea"], font["OS/2"]
    hhea.ascent, hhea.descent, hhea.lineGap = asc, -desc, 0
    os2.sTypoAscender, os2.sTypoDescender, os2.sTypoLineGap = asc, -desc, 0
    os2.sxHeight = round(os2.sxHeight * 0.96)
    os2.sCapHeight = round(os2.sCapHeight * 0.96)
    os2.usWeightClass = 700 if bold else 400
    os2.fsSelection = (os2.fsSelection & ~97) | (32 if bold else 0) | (1 if italic else 0) | (64 if not bold and not italic else 0)
    font["head"].macStyle = int(bold) | (int(italic) << 1)
    font["head"].fontRevision = 1
    output = out / ("studio-humanist-" + cut.lower() + ".ttf")
    font.save(output)
    print(output.name, hashlib.sha256(output.read_bytes()).hexdigest())


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    for file, digest in FILES.items():
        if hashlib.sha256((args.input / file).read_bytes()).hexdigest() != digest:
            raise SystemExit(f"Expected google/fonts {REVISION}/ofl/cabin/{file}")
    args.output.mkdir(parents=True, exist_ok=True)
    for b in [False, True]:
        for i in [False, True]:
            build(args.input, args.output, b, i)
