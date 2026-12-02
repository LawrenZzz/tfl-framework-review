import json, sys, re
from lxml import etree

dump, out = sys.argv[1], sys.argv[2]
FULL_AFTER = sys.argv[3] if len(sys.argv) > 3 else '2026-11-01'
D = json.load(open(dump, encoding='utf-8'))
C, TH, BL, CA = D['comments'], D['threads'], D['blocks'], D['commentAnchor']

by_anchor = {}
for b in BL:
    by_anchor[b['anchor']] = b
# 表内行的上下文：tbl[i]/tr[j] -> 同表所有行
tbl_rows = {}
for b in BL:
    m = re.match(r'/body/tbl\[(\d+)\]', b['anchor'])
    if m:
        tbl_rows.setdefault(m.group(1), []).append(b)

def clean(s):
    return ' '.join((s or '').split())

lines = []
items = []
for root, members in TH.items():
    ms = sorted((C[m] for m in members), key=lambda x: x['date'])
    done = bool(C[root].get('done')) or any(C[m].get('done') for m in members)
    if done:
        continue
    ca = CA.get(root, {})
    seq = ca.get('seq', 0)
    anchor = ca.get('anchor', '')
    recent = ms[-1]['date'] >= FULL_AFTER
    items.append((seq, root, ms, ca, recent))

items.sort()
for seq, root, ms, ca, recent in items:
    sec = ca.get('section', '') or ''
    anchor = ca.get('anchor', '')
    lines.append('')
    lines.append('=' * 96)
    lines.append('THREAD %s  seq=%s  msgs=%d  %s' % (root, seq, len(ms), 'RECENT' if recent else 'OLD'))
    lines.append('TABLE: %s' % sec)
    lines.append('ANCHOR: %s' % anchor)
    b = by_anchor.get(anchor)
    if b:
        lines.append('AT: %s' % clean(b['text'])[:220])
    m = re.match(r'/body/tbl\[(\d+)\]', anchor)
    if m:
        rows = tbl_rows.get(m.group(1), [])
        idx = next((i for i, r in enumerate(rows) if r['anchor'] == anchor), None)
        if idx is not None:
            for r in rows[max(0, idx - 2): idx + 3]:
                mark = '>>' if r['anchor'] == anchor else '  '
                lines.append('%s %s' % (mark, clean(r['text'])[:200]))
    for cm in ms:
        t = clean(cm['text'])
        if not recent:
            t = t[:160]
        lines.append('  [%s %s] %s' % (cm['author'], cm['date'][:16].replace('T', ' '), t))

txt = '\n'.join(lines)
open(out, 'w', encoding='utf-8').write(txt)
print('threads written', len(items), 'chars', len(txt), 'tables', len(tbl_rows))
