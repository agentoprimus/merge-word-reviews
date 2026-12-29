"""Second opinion on real files: every inserted or deleted letter of the reviewed file is in the merged one, or its author has a note.   letters.py <out dir of real.mjs>"""
import collections, glob, json, sys, zipfile
import xml.etree.ElementTree as ET
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
def view(p):
    z = zipfile.ZipFile(p); main = next(n for n in z.namelist() if n.endswith('document.xml') or n.endswith('document2.xml')); c = collections.Counter()
    def walk(e, i, x):
        for k in e:
            t = k.tag.replace(W, '')
            if t in ('ins', 'moveTo'): walk(k, k.get(W + 'author') or '', x)
            elif t in ('del', 'moveFrom'): walk(k, i, k.get(W + 'author') or '')
            elif t in ('t', 'delText'): c[(i, x)] += len(k.text or '')
            else: walk(k, i, x)
    walk(ET.fromstring(z.read(main)), None, None); return c
ok = noted = bad = letters = 0
for j in glob.glob(sys.argv[1] + '/*.json'):
    d = json.load(open(j))
    try: view(j[:-5] + '.in.docx')
    except ET.ParseError: print('not valid XML before the merge:', d['f'][-60:]); continue
    a, b, o = view(j[:-5] + '.in.docx'), view(j[:-5] + '.docx'), view(j[:-5] + '.base.docx'); names = {n['author'] for n in d['notes']}
    diff = [k for k in set(a) | set(b) if a[k] != b[k] and any(k)]; letters += sum(v for k, v in b.items() if any(k))
    if sum(v for (i, x), v in b.items() if i is None) != sum(o.values()): bad += 1; print('ORIGINAL TEXT', d['f'][-70:], sum(v for (i, x), v in b.items() if i is None), sum(o.values()))
    elif not diff: ok += 1
    elif all((i is None or i in names) and (x is None or x in names) or b[(i, x)] > a[(i, x)] for i, x in diff): noted += 1
    else: bad += 1; print('SILENT', d['f'][-70:], [(k, a[k], b[k]) for k in diff][:3])
print('files', ok + noted + bad, '| all letters the same', ok, '| difference is in the notes', noted, '| wrong', bad, '| marked letters', letters)
