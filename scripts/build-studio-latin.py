"""Rebuild the renamed OFL Latin faces from the checked-in Studio Plain cuts.
Run with fonttools[woff]==4.69.1 and brotli==1.2.1. No installed fonts needed.
"""
import argparse
import hashlib
import json
from pathlib import Path
import unicodedata

from fontTools import subset
from fontTools.pens.recordingPen import DecomposingRecordingPen
from fontTools.pens.transformPen import TransformPen
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.ttLib import TTFont

ROOT = Path(__file__).resolve().parents[1] / "src/assets/fonts/compat/latin"
# Public practice DOCX print advances in 2048 units/em, rounded from the
# median per character. Unobserved letters keep the OFL source's metrics.
LEAF = {
    ' ': 444, '!': 516, '"': 926, "'": 520, '(': 723, ')': 723, ',': 516, '-': 516, '.': 516,
    ':': 516, ';': 516, 'A': 1262, 'B': 1200, 'D': 1317, 'E': 1067, 'F': 1001, 'G': 1272, 'I': 565,
    'M': 1749, 'O': 1421, 'P': 1133, 'S': 1047, 'T': 1042, 'U': 1399, 'W': 1815, '[': 723,
    ']': 723, 'a': 1006, 'b': 1139, 'c': 926, 'd': 1126, 'e': 1051, 'f': 694, 'g': 1106, 'h': 1110,
    'i': 446, 'j': 446, 'k': 999, 'l': 469, 'm': 1677, 'n': 1110, 'o': 1145, 'p': 1139, 'q': 1139,
    'r': 727, 's': 858, 't': 735, 'u': 1098, 'v': 983, 'w': 1569, 'x': 1032, 'y': 952, 'z': 934,
    '—': 2048,
}
LEAF_BOLD = {
    ' ': 444, "'": 516, ',': 516, '.': 516, '2': 983, 'A': 1290, 'B': 1225, 'C': 1130, 'D': 1321,
    'E': 1079, 'F': 1006, 'G': 1274, 'I': 571, 'L': 993, 'M': 1769, 'O': 1427, 'P': 1139,
    'Q': 1427, 'R': 1221, 'S': 1071, 'T': 1077, 'a': 1006, 'b': 1137, 'c': 911, 'd': 1126,
    'e': 1049, 'f': 741, 'g': 1128, 'h': 1126, 'i': 510, 'j': 510, 'k': 1044, 'l': 528, 'm': 1704,
    'n': 1126, 'o': 1145, 'p': 1147, 'r': 788, 's': 858, 't': 743, 'u': 1108, 'v': 1001, 'x': 1055,
    'y': 1001,
}
BOOK = {
    ' ': 463, '-': 627, 'C': 1096, 'D': 1243, 'E': 1001, 'G': 1284, 'I': 500, 'L': 858, 'M': 1731,
    'O': 1339, 'P': 1040, 'Q': 1364, 'R': 1090, 'S': 928, 'T': 989, 'U': 1303, 'a': 965, 'b': 1065,
    'c': 870, 'd': 1065, 'e': 1012, 'f': 612, 'h': 1065, 'i': 453, 'j': 471, 'l': 453, 'm': 1620,
    'n': 1065, 'o': 1067, 'p': 1065, 'r': 707, 's': 793, 't': 674, 'u': 1065, 'v': 901, 'w': 1432,
    'y': 903,
}


def build_plain(directory):
    """Rename upstream subsets to respect the Reserved Font Name."""
    manifest = json.loads((ROOT.parents[1] / "SOURCES.json").read_text())
    for entry in manifest:
        if not entry["file"].startswith("compat/latin/studio-plain-"):
            continue
        source = directory / entry["input"]
        if hashlib.sha256(source.read_bytes()).hexdigest() != entry["inputSha256"]:
            raise ValueError(f"Unexpected upstream file: {source}")
        font = TTFont(source, recalcTimestamp=False)
        names = font["name"]
        cut = names.getDebugName(2)
        ps = "StudioPlain-" + cut.replace(" ", "")
        names.names = [r for r in names.names if r.nameID in (0, 5, 13, 14)]
        for key, value in {1: "Studio Plain", 2: cut, 3: "Studio Plain;" + ps,
                           4: "Studio Plain " + cut, 6: ps, 10: "Latin subset derived from Carlito."}.items():
            names.setName(value, key, 3, 1, 0x409)
        output = ROOT / Path(entry["file"]).name
        font.save(output)
        print(output.name, hashlib.sha256(output.read_bytes()).hexdigest())


def build(family, weight, advances):
    source = ROOT / f"studio-plain-{weight}-normal.woff2"
    font = TTFont(source, recalcTimestamp=False)
    assert font["head"].unitsPerEm == 2048
    options = subset.Options()
    options.hinting = False
    options.name_IDs = ["*"]
    options.layout_features = []
    options.drop_tables += ["GPOS", "GDEF", "GSUB", "kern"]
    sub = subset.Subsetter(options=options)
    sub.populate(unicodes=font.getBestCmap())
    sub.subset(font)
    glyphs = font.getGlyphSet()
    shapes = {}
    for cp, name in font.getBestCmap().items():
        base = " " if cp == 160 else unicodedata.normalize("NFD", chr(cp))[0]
        target = advances.get(base)
        original = font["hmtx"][name][0]
        if not target or not original:
            continue
        scale = min(1.12, target / original)
        dx = (target - original * scale) / 2
        pen = DecomposingRecordingPen(glyphs)
        glyphs[name].draw(pen)
        drawn = TTGlyphPen(None)
        pen.replay(TransformPen(drawn, (scale, 0, 0, 1, dx, 0)))
        shape = drawn.glyph()
        shape.recalcBounds(font["glyf"])
        shapes[name] = shape, (target, shape.xMin if shape.numberOfContours else 0)
    for name, (shape, metrics) in shapes.items():
        font["glyf"][name] = shape
        font["hmtx"][name] = metrics

    cut = "Bold" if weight == 700 else "Regular"
    ps = family.replace(" ", "") + "-" + cut
    names = font["name"]
    names.names = [r for r in names.names if r.nameID in (0, 13, 14)]
    for key, value in {1: family, 2: cut, 3: "1.000;" + ps, 4: family + " " + cut,
                       5: "Version 1.000", 6: ps, 10: "Modified spacing. Derived from Carlito."}.items():
        names.setName(value, key, 3, 1, 0x409)
    font["head"].fontRevision = 1
    output = ROOT / (family.lower().replace(" ", "-") + "-" + cut.lower() + ".woff2")
    font.save(output)
    print(output.name, hashlib.sha256(output.read_bytes()).hexdigest())


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", type=Path, help="files directory of @fontsource/carlito 6.0.1")
    args = parser.parse_args()
    if args.source:
        build_plain(args.source)
    build("Studio Leaf", 400, LEAF)
    build("Studio Leaf", 700, LEAF_BOLD)
    build("Studio Book", 400, BOOK)
