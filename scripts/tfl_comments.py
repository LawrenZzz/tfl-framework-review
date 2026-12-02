# -*- coding: utf-8 -*-
"""docx 全文手术小工具（不经过 officecli，避免它重编 id / 改写时区）。

    python comments.py count      <docx>
    python comments.py diag       <docx> [--prefix 【统计-]      # 每条回复的父批注是否有效
    python comments.py reparent   <docx> <replyId:rootId,...>    # 直接把孤儿回复挂回指定根批注
    python comments.py clean-math <docx>                         # 删掉误插在公式(m:r)里的空 w:ins/w:del
    python comments.py tz         <docx> [--tz +08:00]           # 把 Z 结尾的 w:date 统一成本地偏移
    python comments.py strip-tags <docx>                         # 打印正文里仍然带批注编号的修订/回复（只报不改）

为什么不直接用 officecli：它每次保存都会重编批注 id、把 +08:00 改回 Z，而且不支持在公式
里安全地放修订。凡是"最后一遍"的清理，都走这里，走完不要再让 officecli 打开文件。
"""
import datetime as dt
import os
import re
import sys
import zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
W15 = 'http://schemas.microsoft.com/office/word/2012/wordml'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
CX = 'http://schemas.microsoft.com/office/word/2010/wordml'


def q(t):
    return '{%s}%s' % (W, t)


def read(docx, name):
    with zipfile.ZipFile(docx) as z:
        return etree.fromstring(z.read(name))


def write(docx, parts):
    """parts: {partname: element} — 其余部件原样复制。"""
    tmp = docx + '.new'
    with zipfile.ZipFile(docx) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename in parts:
                zout.writestr(item, etree.tostring(parts[item.filename], xml_declaration=True,
                                                   encoding='UTF-8', standalone=True))
            else:
                zout.writestr(item, zin.read(item.filename))
    os.replace(tmp, docx)


def ctext(c):
    return ''.join(t.text or '' for t in c.iter(q('t')))


def allt(e):
    """段内可见文字：正文 t 加删除痕迹 delText。"""
    return ''.join((x.text or '') for x in e.iter(q('t'), q('delText')))


def cpara(c):
    ps = c.findall(q('p'))
    if not ps:
        return None
    p = ps[-1]
    return p.get('{%s}paraId' % W14) or p.get('{%s}paraId' % W15)


def cmd_count(docx):
    doc = read(docx, 'word/document.xml')
    try:
        cm = read(docx, 'word/comments.xml')
    except KeyError:
        cm = None
    ins = len(doc.findall('.//' + q('ins')))
    dele = len(doc.findall('.//' + q('del')))
    comments = len(cm.findall(q('comment'))) if cm is not None else 0
    print('w:ins=%d w:del=%d comments=%d' % (ins, dele, comments))
    authors = {}
    for e in doc.iter(q('ins'), q('del')):
        a = e.get(q('author')) or '?'
        authors[a] = authors.get(a, 0) + 1
    if cm is not None:
        for c in cm.findall(q('comment')):
            a = c.get(q('author')) or '?'
            authors[a] = authors.get(a, 0) + 1
    for a, n in sorted(authors.items(), key=lambda x: -x[1]):
        print('  %-14s %d' % (a, n))


def cmd_states(docx, only_resolved=False):
    """列出每条线程的"已解决"(w15:done) 状态。

    Word / WPS 里点过"已解决"的批注，在 commentsExtended.xml 里是 w15:done="1"。
    这类线程对方认为已经闭环：**不要再回复，也不要再动它锚定的正文**。
    """
    cm = read(docx, 'word/comments.xml')
    ext = read(docx, 'word/commentsExtended.xml')
    byid = {c.get(q('id')): c for c in cm.findall(q('comment'))}
    pid2id = {}
    for cid, c in byid.items():
        p = cpara(c)
        if p:
            pid2id[p] = cid
    parent_of, done_of = {}, {}
    for ce in ext:
        pid = ce.get('{%s}paraId' % W15)
        parent_of[pid] = ce.get('{%s}paraIdParent' % W15)
        done_of[pid] = ce.get('{%s}done' % W15) in ('1', 'true', 'True')
    # 线程根
    roots = {}
    for cid in byid:
        seen, cur = set(), cid
        while cur in byid and cid not in seen:
            seen.add(cid)
            p = parent_of.get(cpara(byid[cur]))
            nxt = pid2id.get(p, '') if p else ''
            if not nxt or nxt == cur:
                break
            cur = nxt
        roots.setdefault(cur, []).append(cid)
    resolved = sum(1 for r in roots if done_of.get(cpara(byid[r]), False))
    print('comments=%d threads=%d resolved_threads=%d open_threads=%d'
          % (len(byid), len(roots), resolved, len(roots) - resolved))
    for r in sorted(roots, key=lambda x: int(x)):
        d = done_of.get(cpara(byid[r]), False)
        if only_resolved and not d:
            continue
        print('%s root=%-4s msgs=%d %-8s | %s' % (
            'DONE    ' if d else 'OPEN    ', r, len(roots[r]),
            (byid[r].get(q('author')) or '')[:8], ctext(byid[r])[:56].replace('\n', ' ')))


def cmd_diag(docx, prefix=''):
    cm = read(docx, 'word/comments.xml')
    ext = read(docx, 'word/commentsExtended.xml')
    doc = read(docx, 'word/document.xml')
    byid = {c.get(q('id')): c for c in cm.findall(q('comment'))}
    pid2id = {}
    for cid, c in byid.items():
        p = cpara(c)
        if p:
            pid2id[p] = cid
    parents = {ce.get('{%s}paraId' % W15): ce.get('{%s}paraIdParent' % W15)
               for ce in ext}
    refs = set(r.get(q('id')) for r in doc.iter(q('commentReference')))
    bad = 0
    print('comments=%d extended=%d refs=%d' % (len(byid), len(parents), len(refs)))
    for cid in sorted(byid, key=lambda x: int(x)):
        c = byid[cid]
        t = ctext(c)
        if prefix and not t.startswith(prefix):
            continue
        p = parents.get(cpara(c))
        par = byid.get(pid2id.get(p, '')) if p else None
        ok = bool(p) and pid2id.get(p) in refs
        if not ok:
            bad += 1
        print('%s id=%s parent=%s -> %s | %s | %s' % (
            'OK   ' if ok else 'ORPHAN', cid, p, pid2id.get(p) if p else None,
            (par.get(q('author')) if par is not None else '-'),
            t[:44].replace('\n', ' ')))
    print('orphans=%d' % bad)
    if bad:
        print('修法：python comments.py reparent <docx> <replyId:rootId,...>')
        print('若不知道 rootId，就按"该回复所在段落"找同段的那条根批注，见 references/xml-surgery.md')


def cmd_reparent(docx, pairs):
    cm = read(docx, 'word/comments.xml')
    ext = read(docx, 'word/commentsExtended.xml')
    byid = {c.get(q('id')): c for c in cm.findall(q('comment'))}
    ext_by = {ce.get('{%s}paraId' % W15): ce for ce in ext}
    for pair in pairs.split(','):
        rid, root = pair.split(':')
        r, p = byid.get(rid), byid.get(root)
        if r is None or p is None:
            print('SKIP %s->%s (存在: reply=%s root=%s)' % (rid, root, r is not None, p is not None))
            continue
        ce = ext_by.get(cpara(r))
        if ce is None:
            print('NO-EXT %s：commentsExtended 里没有这条回复的 paraId，需重新 add' % rid)
            continue
        ce.set('{%s}paraIdParent' % W15, cpara(p))
        print('SET %s -> %s' % (rid, root))
    write(docx, {'word/commentsExtended.xml': ext})


def cmd_clean_math(docx):
    doc = read(docx, 'word/document.xml')
    removed = kept = 0
    for e in list(doc.iter(q('ins'), q('del'))):
        par = e.getparent()
        if par is None or etree.QName(par).namespace != M:
            continue
        txt = ''.join(t.text or '' for t in e.iter(q('t'), q('delText')))
        if txt.strip():
            kept += 1
        else:
            par.remove(e)
            removed += 1
    print('removed=%d kept=%d' % (removed, kept))
    if removed:
        write(docx, {'word/document.xml': doc})


def cmd_tz(docx, tz='+08:00'):
    sign = 1 if tz[0] == '+' else -1
    off = dt.timedelta(hours=int(tz[1:3]), minutes=int(tz[4:6])) * sign
    parts = {}
    for name in ('word/document.xml', 'word/comments.xml', 'word/commentsExtended.xml',
                 'word/people.xml', 'word/footnotes.xml', 'word/endnotes.xml'):
        try:
            parts[name] = read(docx, name)
        except KeyError:
            pass
    n = 0
    for root in parts.values():
        for e in root.iter():
            for attr in ('date', 'dateUtc'):
                k = '{%s}%s' % (W, attr)
                v = e.get(k)
                if not v or not v.endswith('Z'):
                    continue
                m = re.match(r'(\d{4}-\d{2}-\d{2})T(\d{2}):(\d{2}):(\d{2})', v)
                if not m:
                    continue
                t = dt.datetime.fromisoformat('%sT%s:%s:%s' % m.groups()) + off
                e.set(k, t.strftime('%Y-%m-%dT%H:%M:%S') + tz)
                n += 1
    print('rewritten %d dates -> %s' % (n, tz))
    if n:
        write(docx, parts)


CCODE = re.compile(r'(?<![A-Za-z0-9])C(\d{1,4})(?![\dA-Za-z])')
TRACE = re.compile(r'(落实[^，。；]{0,12}澄清|按[^，。；]{0,8}澄清|根据[^，。；]{0,8}沟通|见批注|见第\s*\d+\s*条批注|回应批注)')
# C24/C48/C72 在 PK 文件里是采血时点标签（C24h 即给药后 24 小时），不是批注编号。
PK_POINT = {'24', '48', '72'}


def ccode_hit(t):
    for m in CCODE.finditer(t):
        if m.group(1) in PK_POINT and not m.group(1).startswith('0'):
            continue
        return True
    return False


def cmd_strip_tags(docx):
    """只检查，不改：正文修订文字与批注回复里不该出现的溯源措辞。"""
    doc = read(docx, 'word/document.xml')
    bad = 0
    for tag in ('ins', 'del'):
        for e in doc.iter(q(tag)):
            t = ''.join((x.text or '') for x in e.iter(q('t'), q('delText')))
            if not t:
                continue
            if ccode_hit(t) or TRACE.search(t):
                bad += 1
                print('[%s %s] %s' % (e.get(q('author')), e.get(q('date')), t[:80]))
    try:
        cm = read(docx, 'word/comments.xml')
    except KeyError:
        cm = None
    if cm is not None:
        for c in cm.findall(q('comment')):
            t = ctext(c)
            if ccode_hit(t) or TRACE.search(t):
                bad += 1
                print('[comment %s %s] %s' % (c.get(q('author')), c.get(q('date')), t[:80]))
    print('suspect=%d' % bad)


def _mine(e, authors, dates):
    a = e.get(q('author')) or ''
    d = e.get(q('date')) or ''
    return (not authors or a in authors) and (not dates or any(d.startswith(x) for x in dates))


def cmd_drop_reply(docx, ids, authors=None, dates=None):
    """整条删除自己加的回复批注（批注本体 + commentEx + 正文里的 range/reference）。

    用在"这条线程对方已经标为已解决，不该再回复"的返工上。
    """
    ids = set(str(i) for i in ids)
    parts = {}
    cm = read(docx, 'word/comments.xml')
    ex = read(docx, 'word/commentsExtended.xml')
    doc = read(docx, 'word/document.xml')
    doomed = []
    for c in list(cm.findall(q('comment'))):
        cid = c.get(q('id'))
        if cid not in ids:
            continue
        if not _mine(c, authors, dates):
            print('SKIP id=%s 非本人或非指定日期' % cid)
            continue
        ps = c.findall(q('p'))
        pid = None
        if ps:
            pid = ps[-1].get('{%s}paraId' % W14) or ps[-1].get('{%s}paraId' % W15)
        doomed.append((cid, pid))
        cm.remove(c)
    pids = set(p for _, p in doomed if p)
    removed_ex = 0
    for ce in list(ex):
        pid = ce.get('{%s}paraId' % W15)
        if pid in pids:
            ex.remove(ce)
            removed_ex += 1
        elif ce.get('{%s}paraIdParent' % W15) in pids:
            del ce.attrib['{%s}paraIdParent' % W15]
    for cid in ids:
        for e in list(doc.iter(q('commentRangeStart'), q('commentRangeEnd'))):
            if e.get(q('id')) == cid:
                e.getparent().remove(e)
        for e in list(doc.iter(q('commentReference'))):
            if e.get(q('id')) == cid:
                r = e.getparent()
                if r is not None and len(r) <= 2:
                    r.getparent().remove(r)
                else:
                    e.getparent().remove(e)
    write(docx, {'word/comments.xml': cm,
                 'word/commentsExtended.xml': ex,
                 'word/document.xml': doc})
    print('dropped replies=%d commentEx=%d ids=%s' % (len(doomed), removed_ex, ','.join(sorted(ids, key=lambda x: int(x)))))


def _revert_in(p, authors, dates):
    """把段落里本人的 ins 删掉、del 解包成正常文本，返回改动条数。"""
    n = 0
    for i in list(p.iter(q('ins'))):
        if not _mine(i, authors, dates):
            continue
        i.getparent().remove(i)
        n += 1
    for d in list(p.iter(q('del'))):
        if not _mine(d, authors, dates):
            continue
        par = d.getparent()
        if par is None:
            continue
        idx = list(par).index(d)
        for child in list(d):
            for dt in list(child.iter(q('delText'))):
                t = etree.SubElement(child, q('t'))
                t.text = dt.text
                dt.getparent().remove(dt)
            par.insert(idx, child)
            idx += 1
        par.remove(d)
        n += 1
    return n


def cmd_revert(docx, roots, authors=None, dates=None):
    """回退指定线程锚点所在段落里本人做的修订（ins 删掉、del 还原）。

    用于"这条线程已解决，不该再改稿"。同时带批注锚点的段落只处理一次。
    """
    roots = set(str(r) for r in roots)
    doc = read(docx, 'word/document.xml')
    para_of_root = {}
    for e in doc.iter(q('commentRangeStart')):
        cid = e.get(q('id'))
        p = e.getparent()
        while p is not None and p.tag != q('p'):
            p = p.getparent()
        if p is not None:
            para_of_root.setdefault(cid, p)
    n = 0
    for r in sorted(roots, key=lambda x: int(x)):
        p = para_of_root.get(r)
        if p is None:
            print('MISS root=%s 找不到锚点段落' % r)
            continue
        k = _revert_in(p, authors, dates)
        n += k
        print('REVERT root=%s edits=%d | %s' % (r, k, ''.join(x.text or '' for x in p.iter(q('t')))[:70]))
    print('reverted=%d' % n)
    if n:
        write(docx, {'word/document.xml': doc})


def cmd_unmark(docx, needles):
    """删掉含指定旧文案的 w:del，并把配套 w:ins 提上来：该处只剩新句子、不留删除线。

    用于"旧句子本身就是违规措辞"的场景——留着删除痕迹等于把违规文案留在正文。
    只按段落匹配，一次处理一个段落里的全部 del/ins。
    """
    doc = read(docx, 'word/document.xml')
    hits = 0
    for p in list(doc.iter(q('p'))):
        dels = [d for d in p.iter(q('del')) if d.getparent() is not None]
        dtext = ''.join(''.join(x.text or '' for x in d.iter(q('delText'))) for d in dels)
        if not dtext or not any(n in dtext for n in needles):
            continue
        hits += 1
        for d in dels:
            d.getparent().remove(d)
        for i in list(p.iter(q('ins'))):
            par = i.getparent()
            if par is None:
                continue
            idx = list(par).index(i)
            for child in list(i):
                par.insert(idx, child)
                idx += 1
            par.remove(i)
        print('UNMARK %s' % ''.join(x.text or '' for x in p.iter(q('t')))[:120])
    print('unmarked=%d' % hits)
    if hits:
        write(docx, {'word/document.xml': doc})


KEEP_IN_CELL = {'pPr', 'commentRangeStart', 'commentRangeEnd', 'commentReference'}


def cmd_blank_cell(docx, needle):
    """把含 needle 的表格行的对应单元格清空（保留批注锚点），用于"整行已删但原因栏不合规"。"""
    doc = read(docx, 'word/document.xml')
    n = 0
    for tr in list(doc.iter(q('tr'))):
        if needle not in allt(tr):
            continue
        n += 1
        for tc in list(tr.iter(q('tc'))):
            if needle not in allt(tc):
                continue
            for p in list(tc.iter(q('p'))):
                for child in list(p):
                    nm = etree.QName(child).localname
                    if nm in KEEP_IN_CELL:
                        continue
                    if nm == 'r' and child.find(q('commentReference')) is not None:
                        for sub in list(child):
                            if etree.QName(sub).localname != 'commentReference':
                                child.remove(sub)
                        continue
                    p.remove(child)
    print('blanked rows=%d' % n)
    if n:
        write(docx, {'word/document.xml': doc})


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        return 1
    cmd, docx = sys.argv[1], sys.argv[2]
    rest = sys.argv[3:]
    if cmd == 'count':
        cmd_count(docx)
    elif cmd == 'diag':
        cmd_diag(docx, rest[0] if rest else '')
    elif cmd == 'reparent':
        cmd_reparent(docx, rest[0])
    elif cmd == 'clean-math':
        cmd_clean_math(docx)
    elif cmd == 'tz':
        cmd_tz(docx, rest[0] if rest else '+08:00')
    elif cmd == 'strip-tags':
        cmd_strip_tags(docx)
    elif cmd == 'unmark':
        cmd_unmark(docx, rest)
    elif cmd == 'blank-cell':
        cmd_blank_cell(docx, rest[0])
    elif cmd == 'states':
        cmd_states(docx, only_resolved=('--done' in rest))
    elif cmd in ('drop-reply', 'revert'):
        authors, dates, args = None, None, []
        for x in rest:
            if x.startswith('--author='):
                authors = set(a.strip() for a in x[9:].split(',') if a.strip())
            elif x.startswith('--date='):
                dates = [x[7:].strip()]
            else:
                args.append(x)
        if not authors:
            print('缺少 --author=（只删/回退本人写的东西）')
            return 1
        ids = [i for a in args for i in a.split(',') if i.strip()]
        (cmd_drop_reply if cmd == 'drop-reply' else cmd_revert)(docx, ids, authors, dates)
    else:
        print(__doc__)
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
