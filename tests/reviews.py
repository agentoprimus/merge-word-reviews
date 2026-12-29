"""Random reviews with known truth. make: writes cases; check: every reviewer's copy must be found again in the merged file.
Shares no code with the merger.   reviews.py make <dir> <count> [seed] | reviews.py check <dir>"""
import json, os, random, re, sys, zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape
WN = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'; W = '{%s}' % WN; W14 = '{http://schemas.microsoft.com/office/word/2010/wordml}'; W15 = '{http://schemas.microsoft.com/office/word/2012/wordml}'
NS = f'xmlns:w="{WN}" xmlns:w14="{W14[1:-1]}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; WORDS = 'the a report shall must not budget & <plan> "quoted" Größe 价格 naïve x 🙂 and of team result 42 – end.'.split()

# ---- make
def runs(items, tag='t'):
    """items: (char, format, link) -> runs"""
    out, i = '', 0
    while i < len(items):
        j = i
        while j < len(items) and items[j][1:] == items[i][1:]: j += 1
        body = ''
        for part in re.split('([\t\n])', ''.join(c for c, *_ in items[i:j])):
            if part: body += '<w:tab/>' if part == '\t' else '<w:br/>' if part == '\n' else f'<w:{tag} xml:space="preserve">{escape(part)}</w:{tag}>'
        f = items[i][1]; r = f'<w:r>{"<w:rPr>" + f + "</w:rPr>" if f else ""}{body}</w:r>'
        out += f'<w:hyperlink r:id="rId50">{r}</w:hyperlink>' if items[i][2] and tag == 't' else r; i = j
    return out
class Copy:
    def __init__(s, name, paras, R): s.name, s.paras, s.R, s.n, s.comments = name, paras, R, 100, []
    def at(s): s.n += 1; return f'w:id="{s.n}" w:author="{escape(s.name, {chr(34): '&quot;'})}" w:date="2026-{s.R.randint(1,12):02}-{s.R.randint(1,28):02}T{s.R.randint(0,23):02}:{s.R.randint(0,59):02}:00Z"'
def make_case(R, folder):
    os.makedirs(folder); base = []
    for _ in range(R.randint(1, 6)):
        t = [] if R.random() < .1 else list(' '.join(R.choice(WORDS) for _ in range(R.randint(1, 12))))
        if t and R.random() < .2: t.insert(R.randint(0, len(t)), R.choice('\t\n'))
        f, link, out = '', False, []
        for ch in t:
            if R.random() < .06: f = R.choice(['', '<w:b/>', '<w:i/>', '<w:b/><w:i/>'])
            if R.random() < .02: link = not link
            out.append((ch, f, link))
        base.append(out)
    cells = R.random() < .3 and len(base) > 2; style = [R.choice(['', '', '<w:pStyle w:val="Heading1"/>', '<w:jc w:val="center"/>']) for _ in base]
    def page(paras):  # paras: list of xml; the first two in a table if cells
        if cells: return '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>' + ''.join(f'<w:tr><w:tc><w:tcPr/>{x}</w:tc></w:tr>' for x in paras[:2]) + '</w:tbl>' + ''.join(paras[2:])
        return ''.join(paras)
    pack(f'{folder}/base.docx', page([f'<w:p>{"<w:pPr>" + s + "</w:pPr>" if s else ""}{runs(b)}</w:p>' for b, s in zip(base, style)]), [])
    for ci in range(R.randint(2, 5)):
        c = Copy(['Anna', 'Bert & Co', 'Cleo "C"', 'Dörte', '李'][ci], base, R); xml, open_comments = [], []
        for pi, items in enumerate(base):
            s = style[pi]; out, last = '', ''; k = 0; first = True
            def word(): return [(ch, R.choice(['', '', '<w:b/>', '<w:u w:val="single"/>']), False) for ch in R.choice(WORDS) + R.choice([' ', '', ' '])]
            def close():
                x = ''
                for q in open_comments[:]:
                    if R.random() < .5: x += end(q); open_comments.remove(q)
                return x
            def end(q): return ''.join(f'<w:commentRangeEnd w:id="{i}"/><w:r><w:commentReference w:id="{i}"/></w:r>' for i in q)
            while True:
                if R.random() < .5: out += close()
                if R.random() < .07: # comment, sometimes with replies
                    q = []
                    for n in range(R.choice([1, 1, 2, 3])):
                        i = len(c.comments); c.comments.append({'id': i, 'at': c.at(), 'text': f'{c.name} note {i} ' + R.choice(WORDS), 'para': f'{0x20000000 + i:08X}', 'parent': q[0] if q else None, 'done': R.random() < .3}); q.append(i); out += f'<w:commentRangeStart w:id="{i}"/>'
                    open_comments.append(q)
                x = R.random()
                if x < .10: out += f'<w:ins {c.at()}>{runs(word())}</w:ins>'
                elif x < .13: out += f'<w:ins {c.at()}><w:del {c.at()}>{runs(word(), "delText")}</w:del></w:ins>'
                elif x < .16: # Enter: what is written so far becomes a paragraph of its own
                    xml.append((pi, f'<w:p><w:pPr>{s if R.random() < .7 else ""}<w:rPr><w:ins {c.at()}/></w:rPr></w:pPr>{out}</w:p>')); out = ''
                if k >= len(items): break
                n = min(len(items) - k, R.randint(1, 14)); part = items[k:k + n]; k += n
                if R.random() < .15:
                    if any(l for *_, l in part) and all(l for *_, l in part) and R.random() < .5: out += f'<w:hyperlink r:id="rId50"><w:del {c.at()}>{runs([(a, b, False) for a, b, _ in part], "delText")}</w:del></w:hyperlink>'
                    else: out += f'<w:del {c.at()}>{runs(part, "delText")}</w:del>'
                elif part[0][2] and all(l for *_, l in part) and R.random() < .3: # Word writes links as fields when a change touches them
                    out += '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK "http://x.example" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + runs([(a, b, False) for a, b, _ in part]) + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                else: out += runs(part)
            if pi == len(base) - 1 or cells:
                for q in open_comments: out += end(q)
                open_comments.clear()
            mark = f'<w:rPr><w:del {c.at()}/></w:rPr>' if R.random() < .06 and pi < len(base) - 1 and not cells else ''
            xml.append((pi, f'<w:p>{"<w:pPr>" + s + mark + "</w:pPr>" if s or mark else ""}{out}</w:p>'))
        pack(f'{folder}/copy{ci}.docx', page([''.join(x for q, x in xml if q == pi) for pi in range(len(base))]), c.comments)
def pack(path, body, comments):
    types = '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    rel = f'<Relationship Id="rId1" Type="{REL}/styles" Target="styles.xml"/><Relationship Id="rId50" Type="{REL}/hyperlink" Target="http://x.example" TargetMode="External"/>'
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        if comments:
            types += '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/><Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>'
            rel += f'<Relationship Id="rId2" Type="{REL}/comments" Target="comments.xml"/><Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>'
            z.writestr('word/comments.xml', f'<w:comments {NS}>' + ''.join(f'<w:comment {re.sub("w:id=.[0-9]+.", "w:id=" + chr(34) + str(c["id"]) + chr(34), c["at"])} w:initials="X"><w:p w14:paraId="{c["para"]}"><w:r><w:t>{escape(c["text"])}</w:t></w:r></w:p></w:comment>' for c in comments) + '</w:comments>')
            z.writestr('word/commentsExtended.xml', f'<w15:commentsEx xmlns:w15="{W15[1:-1]}">' + ''.join(f'<w15:commentEx w15:paraId="{c["para"]}"' + (f' w15:paraIdParent="{comments[c["parent"]]["para"]}"' if c['parent'] is not None else '') + f' w15:done="{int(c["done"])}"/>' for c in comments) + '</w15:commentsEx>')
        z.writestr('[Content_Types].xml', f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">{types}</Types>')
        z.writestr('_rels/.rels', f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr('word/_rels/document.xml.rels', f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rel}</Relationships>')
        z.writestr('word/styles.xml', f'<w:styles {NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style><w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/></w:style></w:styles>')
        z.writestr('word/document.xml', f'<w:document {NS}><w:body>{body}<w:sectPr/></w:body></w:document>')

# ---- check
def load(path):
    """-> (stream of tokens, comments). A token: ('c', char, format, inserted by, deleted by) or ('s'|'e'|'r', comment) or ('p', settings, inserted by, deleted by)"""
    with zipfile.ZipFile(path) as z:
        names = z.namelist(); assert len(names) == len(set(names)), 'part twice'
        for n in names:
            if n.endswith(('.xml', '.rels')): ET.fromstring(z.read(n))
        rel = ET.fromstring(z.read('word/_rels/document.xml.rels')); ids = [r.get('Id') for r in rel]; assert len(ids) == len(set(ids)), 'relationship twice'
        doc = ET.fromstring(z.read('word/document.xml')); types = z.read('[Content_Types].xml').decode(); com = {}
        path_of = {r.get('Type').rsplit('/', 1)[-1]: 'word/' + r.get('Target') if r.get('Target')[0] != '/' else r.get('Target')[1:] for r in rel if r.get('TargetMode') != 'External'}
        if 'comments' in path_of:
            assert path_of['comments'] in types and path_of['commentsExtended'] in types
            ex = {e.get(W15 + 'paraId'): (e.get(W15 + 'paraIdParent'), e.get(W15 + 'done')) for e in ET.fromstring(z.read(path_of['commentsExtended']))}; owner = {}; seen = set()
            for c in ET.fromstring(z.read(path_of['comments'])):
                p = [x.get(W14 + 'paraId') for x in c.iter(W + 'p')][-1]; assert p not in seen, 'paraId twice'; seen.add(p); assert c.get(W + 'id') not in com, 'comment id twice'
                com[c.get(W + 'id')] = [c.get(W + 'author'), c.get(W + 'date'), ''.join(t.text or '' for t in c.iter(W + 't')), p]; owner[p] = com[c.get(W + 'id')]
            for c in com.values(): parent, done = ex[c[3]]; c.append(tuple(owner[parent][:3]) if parent else None); c.append(done)
    by = lambda e: (e.get(W + 'author'), e.get(W + 'date')); out = []; ids = []
    def walk(e, ins, dele):
        for x in e:
            t = x.tag.replace(W, '')
            if t in ('ins', 'del'): ids.append(x.get(W + 'id'))
            if t == 'ins': walk(x, by(x), dele)
            elif t == 'del': walk(x, ins, by(x))
            elif t == 'commentRangeStart': out.append(('s', x.get(W + 'id')))
            elif t == 'commentRangeEnd': out.append(('e', x.get(W + 'id')))
            elif t == 'r':
                pr = x.find(W + 'rPr'); fmt = '' if pr is None else ''.join(sorted(y.tag for y in pr if y.tag != W + 'rStyle'))
                for y in x:
                    k = y.tag.replace(W, '')
                    if k == 'commentReference': out.append(('r', y.get(W + 'id')))
                    elif k in ('t', 'delText'):
                        assert (k == 'delText') == (dele is not None), 'wrong kind of text'; assert y.text == (y.text or '').strip() or y.get('{http://www.w3.org/XML/1998/namespace}space') == 'preserve'
                        for ch in y.text or '': out.append(('c', ch, fmt, ins, dele))
                    elif k in ('tab', 'br'): out.append(('c', {'tab': '\t', 'br': '\n'}[k], fmt, ins, dele))
            elif t == 'p':
                walk(x, None, None); pr = x.find(W + 'pPr'); rp = None if pr is None else pr.find(W + 'rPr'); mi = None if rp is None else rp.find(W + 'ins'); md = None if rp is None else rp.find(W + 'del')
                for q in (mi, md):
                    if q is not None: ids.append(q.get(W + 'id'))
                if pr is not None: order = [y.tag.replace(W, '') for y in pr]; assert order == sorted(order, key=['pStyle', 'jc', 'rPr'].index), 'order in pPr'
                out.append(('p', '' if pr is None else ''.join(ET.tostring(y).decode() for y in pr if y.tag != W + 'rPr'), None if mi is None else by(mi), None if md is None else by(md)))
            elif t in ('pPr', 'tblPr', 'tblGrid', 'tcPr', 'sectPr'): pass
            elif t in ('tbl', 'tr', 'tc'): out.append((t,)); walk(x, ins, dele); out.append(('/' + t,))
            else: walk(x, ins, dele)
    walk(doc.find(W + 'body'), None, None); return out, com, ids
def only(tokens, com, who):
    """What is left when everybody else's changes are rejected and their comments removed (who=None: everybody's)"""
    out = []
    for t in tokens:
        if t[0] in 'ser' and len(t) == 2:
            if com[t[1]][0] == who: c = com[t[1]]; out.append((t[0], tuple(c[:3]) + tuple(c[4:])))
        elif t[0] == 'c':
            if t[3] and t[3][0] != who: continue
            out.append((*t[:4], t[4] if t[4] and t[4][0] == who else None))
        elif t[0] == 'p':
            if t[2] and t[2][0] != who: continue
            out.append((*t[:3], t[3] if t[3] and t[3][0] == who else None))
        else: out.append(t)
    return out
def check(folder, notes):
    res, com, ids = load(f'{folder}/result.docx'); assert len(ids) == len(set(ids)), 'change id twice'; base, bc, _ = load(f'{folder}/base.docx')
    assert only(res, com, None) == base, 'without all changes it is not the original'; twice = 0; copies = sorted(f for f in os.listdir(folder) if f.startswith('copy')); total = 0; marked = {}
    for f in copies:
        want, wc, _ = load(f'{folder}/{f}'); name = ['Anna', 'Bert & Co', 'Cleo "C"', 'Dörte', '李'][int(f[4])]; got, want = only(res, com, name), only(want, wc, name)
        if len(got) != len(want):
            i = next((i for i, (g, w) in enumerate(zip(got, want)) if g[:-1] != w[:-1]), min(len(got), len(want))); raise AssertionError(f'{f}: {len(got)} instead of {len(want)} parts, at {i}: {got[max(0, i - 2):i + 3]} INSTEAD OF {want[max(0, i - 2):i + 3]}')
        mine = [n for n in notes if n['file'] == f]; missing = ''; marks = 0
        for g, w in zip(got, want):
            if g == w: total += g[0] not in ('c', 'p') or bool(g[2 if g[0] == 'p' else 3] or g[3 if g[0] == 'p' else 4]); continue
            assert g[0] == w[0] and g[1:-1] == w[1:-1] and g[-1] is None, f'{f}: {g} instead of {w}' # only a deletion that somebody else has made too
            if g[0] == 'c': missing += w[1]
            else: marks += 1
        listed = ''.join(re.search('“(.*)”', n['text'], re.S)[1] for n in mine if n['text'].startswith('deleted, but already')); assert sorted(missing) == sorted(listed), f'{f}: not listed: {missing!r} / {listed!r}'
        assert marks == sum('paragraph break, but already' in n['text'] for n in mine), f'{f}: paragraph break not listed'
        rest = [n['text'] for n in mine if 'but already' not in n['text']]; assert not rest, f'{f}: unexpected note {rest[:2]}'; twice += len(missing) + marks
    # nothing that nobody wrote
    names = ['Anna', 'Bert & Co', 'Cleo "C"', 'Dörte', '李'][:len(copies)]; assert all(c[0] in names for c in com.values()); return total, twice
if __name__ == '__main__':
    if sys.argv[1] == 'make':
        for i in range(int(sys.argv[3])): make_case(random.Random(f'{sys.argv[4] if len(sys.argv) > 4 else 1}-{i}'), f'{sys.argv[2]}/{i}')
    else:
        notes = json.load(open(f'{sys.argv[2]}/notes.json')); bad = total = twice = 0
        for i in sorted(notes, key=int):
            try: a, b = (notes[i].get('error') and 1 / 0) or check(f'{sys.argv[2]}/{i}', notes[i]['notes']); total += a; twice += b
            except Exception as e:
                bad += 1
                if bad < 8: print('WRONG', i, type(e).__name__, str(e)[:900], notes[i].get('error', ''))
        print(len(notes), 'cases,', bad, 'wrong;', total, 'marks of reviewers found again;', twice, 'letters or breaks deleted by two people, all listed')
