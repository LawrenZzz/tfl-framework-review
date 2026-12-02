import zipfile, sys
from collections import Counter
from lxml import etree
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
def q(t): return '{%s}%s'%(W,t)
docx=sys.argv[1]
z=zipfile.ZipFile(docx); doc=etree.fromstring(z.read('word/document.xml'))
body=doc.find(q('body'))
def bdname(el):
    out={}
    if el is None: return out
    for side in ('top','left','bottom','right','insideH','insideV'):
        e=el.find(q(side))
        out[side]='-' if e is None else '%s/%s'%(e.get(q('val')),e.get(q('sz')))
    return out
tbls=[el for el in body if el.tag==q('tbl')]
print('tables',len(tbls))
sig=Counter(); cellfont=Counter(); fontsizes=Counter(); hdr=Counter()
for t in tbls:
    pr=t.find(q('tblPr')); bd=bdname(pr.find(q('tblBorders')) if pr is not None else None)
    sig[tuple(sorted(bd.items()))]+=1
    rows=t.findall(q('tr'))
    if rows:
        c0=rows[0].find(q('tc'))
        tcp=c0.find(q('tcPr')) if c0 is not None else None
        hdr[tuple(sorted(bdname(tcp.find(q('tcBorders')) if tcp is not None else None).items()))]+=1
    for r in rows:
        for c in r.findall(q('tc')):
            for run in c.iter(q('r')):
                rp=run.find(q('rPr'))
                if rp is not None:
                    s=rp.find(q('sz'))
                    if s is not None: cellfont[s.get(q('val'))]+=1
                if run.find('.//'+q('t')) is not None: fontsizes['run']+=1
print('== tblBorders ==')
for k,v in sig.most_common(6): print(v,dict(k))
print('== first-row tcBorders ==')
for k,v in hdr.most_common(8): print(v,dict(k))
print('== cell sz (half-point) ==')
for k,v in cellfont.most_common(10): print(v,k)
