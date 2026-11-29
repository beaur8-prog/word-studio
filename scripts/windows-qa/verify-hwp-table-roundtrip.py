"""Compare editable table properties in two DOCX exports from the packaged app."""
import argparse
from pathlib import Path
import xml.etree.ElementTree as ET
from zipfile import ZipFile

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def inspect(file, measure):
    with ZipFile(file) as package:
        root = ET.fromstring(package.read('word/document.xml'))
    result = []
    for table_index, table in enumerate(root.iter(W + 'tbl')):
        if measure == 'grid':
            proof = next((v for k, v in table.attrib.items() if k.endswith('}measuredGrid')), None)
            if not proof:
                continue
            widths = tuple(int(col.attrib[W + 'w']) for col in table.findall(W + 'tblGrid/' + W + 'gridCol'))
            if not widths or any(w <= 0 for w in widths) or sum(widths) != int(proof.split()[0]):
                raise ValueError('Measured grid disagrees with its standard Word columns')
            if any(w % 15 for w in widths):
                result.append((table_index, widths))
        else:
            for row_index, row in enumerate(table.findall(W + 'tr')):
                for cell_index, cell in enumerate(row.findall(W + 'tc')):
                    paragraphs = cell.findall(W + 'p')
                    gaps = []
                    for p in paragraphs:
                        spacing = p.find(W + 'pPr/' + W + 'spacing')
                        gaps.append(int(spacing.get(W + 'before', '0')) if spacing is not None else 0)
                    tail = gaps[1:]
                    if gaps and gaps[0] == 0 and len(set(tail)) >= 2 and min(tail) > 0:
                        text = tuple(''.join(t.text or '' for t in p.iter(W + 't')) for p in paragraphs)
                        result.append((table_index, row_index, cell_index, gaps, text))
    return result


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('measure', choices=['grid', 'spacing'])
    parser.add_argument('first', type=Path)
    parser.add_argument('second', type=Path)
    args = parser.parse_args()
    first = inspect(args.first, args.measure)
    if not first:
        raise ValueError('No qualifying source case in the first export')
    if first != inspect(args.second, args.measure):
        raise ValueError('Table properties changed during the second export')
    print('Editable table roundtrip passed', args.measure, len(first))
