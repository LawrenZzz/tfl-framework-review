# -*- coding: utf-8 -*-
"""Apply tracked changes (w:ins / w:del) to a docx without losing existing revisions.

usage: python revision.py <docx> <edits.py>

The edits module defines:
  AUTHOR, DATE                        revision author / ISO datetime
  EDITS       list of (old, new) or (find, old, new)
                                      run-level tracked replacement; `find` locates the
                                      paragraph, `old` is replaced by `new` (new may be '')
  DEL_PARAS   list of str             track-delete the whole paragraph containing str
  DEL_ROWS    list of str             track-delete the whole table row containing str
  INS_AFTER   list of (anchor, text)  track-insert a new paragraph after the paragraph
                                      containing anchor
  FOOTERS     list of (part, old, new)plain (untracked) replacement inside a part,
                                      e.g. word/footer2.xml

Notes:
  * works on word/document.xml + the listed parts, keeps every other part byte-identical
  * backs up to <docx>.bak, appends a per-item log to <docx>.editlog.txt
  * never puts w:ins/w:del inside math (m:r) — such positions are left alone; run
    comments.py clean-math afterwards to drop empty wrappers if any slipped in
  * do NOT let officecli save the file between two runs; restore from .bak first
"""
import importlib.util
import re
import shutil
import sys
import zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = {'w': W}


def q(t):
    return '{%s}%s' % (W, t)


def load_edits(path):
    spec = importlib.util.spec_from_file_location('edits', path)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


class Rev:
    def __init__(self, author, date):
        self.author, self.date, self.n = author, date, 1000

    def nid(self):
        self.n += 1
        return str(self.n)

    def ins(self, text, rPr=None):
        e = etree.Element(q('ins'))
        e.set(q('id'), self.nid()); e.set(q('author'), self.author); e.set(q('date'), self.date)
        r = etree.SubElement(e, q('r'))
        if rPr is not None:
            r.append(etree.fromstring(etree.tostring(rPr)))
        t = etree.SubElement(r, q('t')); t.text = text
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        return e

    def dele(self, text, rPr=None):
        e = etree.Element(q('del'))
        e.set(q('id'), self.nid()); e.set(q('author'), self.author); e.set(q('date'), self.date)
        r = etree.SubElement(e, q('r'))
        if rPr is not None:
            r.append(etree.fromstring(etree.tostring(rPr)))
        t = etree.SubElement(r, q('delText')); t.text = text
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        return e

    def mark(self, tag):
        e = etree.Element(q(tag))
        e.set(q('id'), self.nid()); e.set(q('author'), self.author); e.set(q('date'), self.date)
        return e


def para_text(p):
    return ''.join(t.text or '' for t in p.iter(q('t')))


def t_nodes(p):
    out, pos = [], 0
    for t in p.iter(q('t')):
        s = t.text or ''
        out.append((t, pos, pos + len(s)))
        pos += len(s)
    return out


def replace_in_para(p, old, new, rev):
    nodes = t_nodes(p)
    full = ''.join((t.text or '') for t, _, _ in nodes)
    i = full.find(old)
    if i < 0:
        return False
    j = i + len(old)
    first = next(k for k, (t, s, e) in enumerate(nodes) if s <= i < e)
    last = next(k for k, (t, s, e) in enumerate(nodes) if s < j <= e)
    tf, sf, ef = nodes[first]
    tl, sl, el = nodes[last]
    if first == last:
        body = tf.text or ''
        deltext = body[i - sf:j - sf]
        tail = body[j - sf:]
        tf.text = body[:i - sf]
    else:
        deltext = (tf.text or '')[i - sf:]
        tf.text = (tf.text or '')[:i - sf]
        for k in range(first + 1, last):
            tk = nodes[k][0]
            deltext += (tk.text or '')
            tk.text = ''
        deltext += (tl.text or '')[:j - sl]
        tail = (tl.text or '')[j - sl:]
        tl.text = ''
    run_f = tf.getparent()
    parent = run_f.getparent()
    idx = list(parent).index(run_f)
    rPr = run_f.find(q('rPr'))
    parent.insert(idx + 1, rev.dele(deltext, rPr))
    parent.insert(idx + 2, rev.ins(new, rPr))
    if tail:
        r = etree.Element(q('r'))
        if rPr is not None:
            r.append(etree.fromstring(etree.tostring(rPr)))
        t = etree.SubElement(r, q('t'))
        t.text = tail
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        parent.insert(idx + 3, r)
    return True


def del_para(p, rev):
    for t in list(p.iter(q('t'))):
        txt = t.text or ''
        r = t.getparent()
        if r is None:
            continue
        parent = r.getparent()
        idx = list(parent).index(r)
        d = rev.dele(txt)
        parent.remove(r) if False else None
        parent.insert(idx, d)
        parent.remove(r)
    pPr = p.find(q('pPr'))
    if pPr is None:
        pPr = etree.Element(q('pPr')); p.insert(0, pPr)
    rPr = pPr.find(q('rPr'))
    if rPr is None:
        rPr = etree.SubElement(pPr, q('rPr'))
    if rPr.find(q('del')) is None:
        rPr.append(rev.mark('del'))


def del_row(tr, rev):
    trPr = tr.find(q('trPr'))
    if trPr is None:
        trPr = etree.Element(q('trPr')); tr.insert(0, trPr)
    if trPr.find(q('del')) is None:
        trPr.append(rev.mark('del'))
    for t in list(tr.iter(q('t'))):
        r = t.getparent()
        if r is None:
            continue
        parent = r.getparent()
        idx = list(parent).index(r)
        parent.insert(idx, rev.dele(t.text or ''))
        parent.remove(r)


def ins_para_after(anchor_p, text, rev):
    p = etree.Element(q('p'))
    pPr = anchor_p.find(q('pPr'))
    if pPr is not None:
        pPr = etree.fromstring(etree.tostring(pPr))
        rPr = pPr.find(q('rPr'))
        if rPr is not None:
            pPr.remove(rPr)
        p.append(pPr)
    else:
        etree.SubElement(p, q('pPr'))
    ins = rev.ins(text)
    p.append(ins)
    # mark paragraph mark inserted
    pPr = p.find(q('pPr'))
    rPr = pPr.find(q('rPr'))
    if rPr is None:
        rPr = etree.SubElement(pPr, q('rPr'))
    rPr.append(rev.mark('ins'))
    anchor_p.addnext(p)
    return p


def main():
    docx, editfile = sys.argv[1], sys.argv[2]
    E = load_edits(editfile)
    rev = Rev(E.AUTHOR, E.DATE)
    shutil.copy(docx, docx + '.bak')
    z = zipfile.ZipFile(docx)
    parts = {n: z.read(n) for n in z.namelist()}
    z.close()
    root = etree.fromstring(parts['word/document.xml'])
    body = root.find(q('body'))
    log = []

    for old, new in E.EDITS:
        hits = 0
        for p in body.iter(q('p')):
            if old in para_text(p):
                if replace_in_para(p, old, new, rev):
                    hits += 1
                    log.append('EDIT ok  %s -> %s' % (old[:40], new[:40]))
                    break
        if not hits:
            log.append('!! MISS   %s' % old[:60])

    for anchor, text in E.INS_AFTER:
        done = False
        for p in body.iter(q('p')):
            if anchor in para_text(p):
                ins_para_after(p, text, rev)
                log.append('INS  ok  %s' % text[:40])
                done = True
                break
        if not done:
            log.append('!! MISS-INS %s' % anchor[:60])

    for s in E.DEL_PARAS:
        done = False
        for p in list(body.iter(q('p'))):
            if s in para_text(p):
                del_para(p, rev)
                log.append('DEL  ok  %s' % s[:40])
                done = True
                break
        if not done:
            log.append('!! MISS-DEL %s' % s[:60])

    for s in getattr(E, 'DEL_ROWS', []):
        done = False
        for tr in body.iter(q('tr')):
            if s in ''.join(t.text or '' for t in tr.iter(q('t'))):
                del_row(tr, rev)
                log.append('DELROW ok  %s' % s[:40])
                done = True
                break
        if not done:
            log.append('!! MISS-DELROW %s' % s[:60])

    parts['word/document.xml'] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    for part, old, new in getattr(E, 'FOOTERS', []):
        if part in parts:
            s = parts[part].decode('utf-8')
            if old in s:
                parts[part] = s.replace(old, new).encode('utf-8')
                log.append('FOOT ok  %s' % old[:30])
            else:
                log.append('!! MISS-FOOT %s' % old[:40])
        else:
            log.append('!! NO PART %s' % part)

    tmp = docx + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
        for n, data in parts.items():
            zo.writestr(n, data)
    shutil.move(tmp, docx)
    open(docx + '.editlog.txt', 'w', encoding='utf-8').write('\n'.join(log))
    print('\n'.join(log))


if __name__ == '__main__':
    main()
