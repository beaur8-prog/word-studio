#!/usr/bin/env python3
"""Check the actual Chromium PDFs from tests/page-fidelity.spec.ts locally.

Run with python3 scripts/verify-print-geometry.py <playwright-output>.
Requires pdfminer.six. Test points use synthetic, unique four-character
labels. No text in a user's file is extracted by this fixture checker.
"""
from argparse import ArgumentParser
import json
import logging
from pathlib import Path
import re

from pdfminer.high_level import extract_pages
from pdfminer.layout import LTChar, LTContainer


def letters(node):
    if isinstance(node, LTChar):
        yield node
    elif isinstance(node, LTContainer):
        for child in node:
            yield from letters(child)


def pdf_points(pdf):
    points = {}
    count = 0
    for count, sheet in enumerate(extract_pages(pdf), 1):
        chars = list(letters(sheet))
        for i, letter in enumerate(chars):
            if not re.fullmatch('[A-Z]', letter.get_text()):
                continue
            token = ''.join(c.get_text() for c in chars[i:i + 4])
            if not re.fullmatch('[A-Z][0-9]{3}', token):
                continue
            key = (count, token)
            if key in points:
                raise ValueError(f'Duplicate PDF test point {key}')
            points[key] = (letter.x0 * 96 / 72, (sheet.height - letter.y1) * 96 / 72)
    return points, count


def compare(path):
    painted, count = pdf_points(path.with_name('output.pdf'))
    record = json.loads(path.read_text(encoding='utf-8'))
    printed = {(p['sheet'], p['id']): (p['x'], p['y']) for p in record['print']}
    if not printed or len(printed) != len(record['print']):
        raise ValueError('Missing or repeated source labels')
    if printed.keys() != painted.keys() or count != max(k[0] for k in printed):
        raise ValueError('Missing, extra or displaced PDF label or sheet')
    # PDF font boxes and a DOM range do not have identical ascenders.
    # Measure their absolute difference as well as same-line membership.
    dx = max(abs(painted[k][0] - xy[0]) for k, xy in printed.items())
    dy = max(abs(painted[k][1] - xy[1]) for k, xy in printed.items())
    line_errors = 0
    for (sheet, token), xy in printed.items():
        prior = (sheet, token[0] + f'{int(token[1:]) - 1:03d}')
        if prior in printed:
            same_before = abs(printed[prior][1] - xy[1]) < 4
            same_after = abs(painted[prior][1] - painted[sheet, token][1]) < 4
            if same_before != same_after:
                line_errors += 1
    return {'case': path.parent.name, 'pages': count, 'matched': len(printed),
            'maxXmm': round(dx * 25.4 / 96, 4), 'maxYmm': round(dy * 25.4 / 96, 4),
            'lineErrors': line_errors, 'passed': dx <= 1 and dy <= 3 and not line_errors}


if __name__ == '__main__':
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('results', type=Path)
    args = parser.parse_args()
    logging.getLogger('pdfminer').setLevel(logging.ERROR)
    paths = sorted(args.results.glob('page-fidelity-*/coordinates.json'))
    if len(paths) < 2:
        parser.error('Run both page-fidelity browser tests and keep their output first.')
    report = [compare(p) for p in paths]
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if not all(result['passed'] for result in report):
        raise SystemExit(1)
