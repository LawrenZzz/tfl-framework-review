import zipfile, sys, re
from lxml import etree
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
def q(t): return '{%s}%s'%(W,t)

docx=sys.argv[1]; mode=sys.argv[2] if len(sys.argv)>2 else 'heads'
z=zipfile.ZipFile(docx)
doc=etree.fromstring(z.read('word/document.xml'))
body=doc.find(q('body'))

def text(el):
    return ''.join(t.text or '' for t in el.iter(q('t')))
def style(p):
    ps=p.find(q('pPr'))
    if ps is None: return ''
    s=ps.find(q('pStyle'))
    return s.get(q('val')) if s is not None else ''

heads=[]; tables=[]; body_items=list(body)
for i,el in enumerate(body_items):
    if el.tag==q('p'):
        heads.append((i,'P',style(el),text(el)))
    elif el.tag==q('tbl'):
        rows=el.findall(q('tr'))
        cols=max((len([c for c in r if c.tag==q('tc')]) for r in rows), default=0)
        # caption = nearest preceding non-empty paragraph
        cap=''
        for j in range(i-1,-1,-1):
            if body_items[j].tag==q('p'):
                t=text(body_items[j]).strip()
                if t: cap=t; break
        tables.append((i,len(rows),cols,cap))

if mode=='heads':
    print('body items',len(body_items),'paras',len(heads),'tables',len(tables))
    for i,k,s,t in heads:
        if not t.strip(): continue
        if s and ('Heading' in s or '标题' in s or 'TOC' in s or s.lower().startswith('1') or s.startswith('2')):
            print('%5d %-14s %s'%(i,s,t[:90]))
elif mode=='tables':
    for i,r,c,cap in tables:
        print('%5d  rows=%-4d cols=%-3d  %s'%(i,r,c,cap[:80]))
elif mode=='all':
    lo=int(sys.argv[3]); hi=int(sys.argv[4])
    for i,el in enumerate(body_items):
        if not (lo<=i<=hi): continue
        if el.tag==q('p'):
            t=text(el)
            if t.strip(): print('%5d P %-12s %s'%(i,style(el),t[:300]))
        elif el.tag==q('tbl'):
            rows=el.findall(q('tr'))
            print('%5d TBL rows=%d'%(i,len(rows)))
            for k,r in enumerate(rows):
                cells=[' '.join(text(c).split()) for c in r.findall(q('tc'))]
                print('      r%-2d %s'%(k,' | '.join(cells)[:280]))
