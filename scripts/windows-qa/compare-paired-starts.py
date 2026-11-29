"""Summarize source-relative paragraph pages, without publishing document content."""
import json
import sys
from collections import Counter
from pathlib import Path

before, after = (json.loads(Path(name).read_text()) for name in sys.argv[1:])
old = {row['key']: row for row in before['rows']}
new = {row['key']: row for row in after['rows']}
if old.keys() != new.keys() or not old:
    raise ValueError('The source-derived keys must be identical and nonempty')
buckets = {}
for key, a in old.items():
    b = new[key]
    if a['source'] != b['source']:
        raise ValueError('Different native source page')
    stats = buckets.setdefault((a['source'] - 1) // 10, Counter())
    if a['actual'] is None or b['actual'] is None:
        stats['unmatched'] += 1
        continue
    stats['compared'] += 1
    stats['before'] += a['source'] == a['actual']
    stats['after'] += b['source'] == b['actual']
    stats['gain'] += a['actual'] != a['source'] == b['actual']
    stats['loss'] += b['actual'] != b['source'] == a['actual']
print('WINDOWS_PAIRED_FOLIO', before['sourcePages'], before['pages'], after['pages'])
for bucket, stats in sorted(buckets.items()):
    print('WINDOWS_PAIRED_BAND', bucket * 10 + 1, json.dumps(stats, sort_keys=True))
