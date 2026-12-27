"""Compare matching Word for the web and Studio PDF exports, offline.

Requires pdfplumber 0.11.9. Defaults to the public practice IDs listed next
to this file. Outputs counts/coordinates only. No documents are uploaded.
"""
import argparse
from collections import Counter
import json
import logging
from pathlib import Path
import unicodedata

import pdfplumber


def read_pdf(path):
    pages = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            glyphs = []
            for item in page.chars:
                if "(cid:" in item["text"]:
                    continue
                x, y = item["matrix"][4:6]
                for c in unicodedata.normalize("NFKC", item["text"]).lower():
                    if c.isalnum():
                        glyphs.append((c, round(x, 3), round(page.height - y, 3)))
            pages.append(glyphs)
            page.close()
    return pages


def index(pages):
    # Never join fragments across page boundaries. A repeated footer can
    # occur before or after the body in the two PDF content streams.
    unique = {}
    for page, glyphs in enumerate(pages):
        text = "".join(g[0] for g in glyphs)
        for i in range(5, len(text) - 5):
            token = text[i - 5:i + 6]
            _, x, y = glyphs[i]
            new_line = abs(y - glyphs[i - 1][2]) > 4
            unique[token] = None if token in unique else (page, x, y, new_line)
    return unique


def within_tolerance(u, v):
    return u[0] == v[0] and abs(u[1] - v[1]) <= 3 and abs(u[2] - v[2]) <= 3


def common_anchors(reference, before, after, previous_reference=None):
    """Compare a fixed set of tokens, optionally using two generations of DOCX.

    A new HWP conversion also changes what Word prints. Compare each Studio
    output against its own Word export, counting only tokens unique in every
    output. The Word line starts in that intersection can still differ.
    """
    a, b, c = index(reference), index(before), index(after)
    prior = a if previous_reference is None else index(previous_reference)
    shared = [(prior[key], b[key], p, c[key]) for key, p in a.items()
              if p and b.get(key) and c.get(key) and prior.get(key)]
    hits = [(within_tolerance(r0, old), within_tolerance(r1, new))
            for r0, old, r1, new in shared]
    result = {
        "anchors": len(shared),
        "beforeWithin3pt": sum(old for old, _ in hits),
        "afterWithin3pt": sum(new for _, new in hits),
        "gained": sum(new and not old for old, new in hits),
        "lost": sum(old and not new for old, new in hits),
        "wordLineStarts": sum(r1[3] for _, _, r1, _ in shared),
        "beforeSharedLineStarts": sum(r0[3] and old[3] for r0, old, _, _ in shared),
        "afterSharedLineStarts": sum(r1[3] and new[3] for _, _, r1, new in shared),
    }
    if previous_reference is not None:
        result["beforeWordLineStarts"] = sum(r0[3] for r0, _, _, _ in shared)
    return result


def compare(reference, studio):
    a, b = index(reference), index(studio)
    pairs = [(p, b[key]) for key, p in a.items() if p and b.get(key)]
    local = [(u, v) for u, v in pairs if u[0] == v[0]]
    dx = [abs(u[1] - v[1]) for u, v in local]
    dy = [abs(u[2] - v[2]) for u, v in local]

    def p90(values):
        return round(sorted(values)[round((len(values) - 1) * .9)], 2) if values else None

    return {
        "wordPages": len(reference),
        "studioPages": len(studio),
        "wordChars": sum(map(len, reference)),
        "studioChars": sum(map(len, studio)),
        "equalPageInventories": sum(Counter(t[0] for t in u) == Counter(t[0] for t in v)
                                    for u, v in zip(reference, studio)),
        "anchors": len(pairs),
        "samePage": len(local),
        "within3pt": sum(within_tolerance(u, v) for u, v in local),
        "p90Xpt": p90(dx),
        "p90Ypt": p90(dy),
        "wordLineStarts": sum(u[3] for u, _ in pairs),
        "studioLineStarts": sum(v[3] for _, v in pairs),
        "sharedLineStarts": sum(u[3] and v[3] for u, v in pairs),
    }


def main():
    logging.getLogger("pdfminer").setLevel(logging.ERROR)
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("word", type=Path, help="Directory of <id>.pdf Word exports")
    parser.add_argument("studio", type=Path, help="Directory of <id>.pdf Studio exports")
    parser.add_argument("ids", nargs="*", help="Optional basenames without extension")
    parser.add_argument("--before", type=Path, help="Optional previous Studio exports for a three-way comparison")
    parser.add_argument("--before-word", type=Path,
                        help="Word exports of the previous DOCX files when the conversion also changed")
    args = parser.parse_args()
    if args.before_word is not None and args.before is None:
        parser.error("--before-word requires --before")
    manifest = Path(__file__).with_name("public-sources.json")
    ids = args.ids or [item["id"] for item in json.loads(manifest.read_text("utf-8"))["word"]]
    result = {}
    for key in ids:
        if not key or key != Path(key).name:
            parser.error("Expected PDF basenames only")
        name = key + ".pdf"
        reference, current = read_pdf(args.word / name), read_pdf(args.studio / name)
        result[key] = compare(reference, current)
        if args.before is not None:
            prior = read_pdf(args.before_word / name) if args.before_word is not None else None
            result[key]["common"] = common_anchors(reference, read_pdf(args.before / name), current, prior)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
