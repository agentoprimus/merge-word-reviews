"""Random reviews that are hard to tell apart: people with the same name, no dates, the same minute, the same comment again and again,
and people who worked on somebody else's copy. Shares no code with the merger.   shared.py make <dir> <count> [seed] | shared.py check <dir>"""
import collections, copy, json, os, random, re, sys
from xml.sax.saxutils import escape
from reviews import load, pack
C = collections.Counter; DATES = ['2026-12-01T10:00:00Z', '2026-12-01T10:01:00Z', None]
class Doc:
    """tokens: [char or '¶', inserted by, deleted by, {comments that start before}, [comments that end after]]; a person: (name, date)"""
    def __init__(s, tokens, comments): s.t, s.c = tokens, comments
def xml(d):
    n = [1000]
    def at(p): n[0] += 1; return f'w:id="{n[0]}" w:author="{escape(p[0])}"' + (f' w:date="{p[1]}"' if p[1] else '')
    out, line = '', ''; i = 0
    while i < len(d.t):
        ch, ins, dele, starts, ends = d.t[i]; line += ''.join(f'<w:commentRangeStart w:id="{c}"/>' for c in starts)
        if ch == '¶':
            line += ''.join(f'<w:commentRangeEnd w:id="{c}"/><w:r><w:commentReference w:id="{c}"/></w:r>' for c in ends); m = (f'<w:ins {at(ins)}/>' if ins else '') + (f'<w:del {at(dele)}/>' if dele else '')
            out += '<w:p>' + (f'<w:pPr><w:rPr>{m}</w:rPr></w:pPr>' if m else '') + line + '</w:p>'; line = ''; i += 1; continue
        j = i + 1
        while j < len(d.t) and not d.t[j - 1][4] and not d.t[j][3] and d.t[j][0] != '¶' and d.t[j][1:3] == [ins, dele]: j += 1
        tag = 'delText' if dele else 't'; r = f'<w:r><w:{tag} xml:space="preserve">{escape("".join(x[0] for x in d.t[i:j]))}</w:{tag}></w:r>'
        if dele: r = f'<w:del {at(dele)}>{r}</w:del>'
        if ins: r = f'<w:ins {at(ins)}>{r}</w:ins>'
        line += r + ''.join(f'<w:commentRangeEnd w:id="{c}"/><w:r><w:commentReference w:id="{c}"/></w:r>' for c in d.t[j - 1][4]); i = j
    return out
def save(d, path):
    def at(c): return f'w:id="{c["id"]}" w:author="{escape(c["by"][0])}"' + (f' w:date="{c["by"][1]}"' if c['by'][1] else '')
    pack(path, xml(d), [{**c, 'at': at(c)} for c in d.c])
def review(R, d, name):
    d = copy.deepcopy(d); fixed = R.choice(DATES)
    def me(): return (name, fixed if R.random() < .7 else R.choice(DATES) if fixed else None)
    for _ in range(R.randint(1, 7)):
        x, i = R.random(), R.randrange(len(d.t))
        if x < .4: # type something; at the end of an insertion of one's own Word would write the same author again
            by = me(); d.t[i:i] = [[ch, by, None, [], []] for ch in R.choice(['big ', 'a', 'very ', 'big red ', 'x', ', and'])]
        elif x < .5: d.t[i:i] = [['¶', me(), None, [], []]]
        elif x < .75:
            by = me(); j = min(len(d.t) - 1, i + R.randint(1, 12))
            for t in d.t[i:j]:
                if t[0] != '¶' and not t[2]: t[2] = by
        elif x < .92 or not d.c:
            c = {'id': len(d.c), 'by': me(), 'text': R.choice(['OK', 'Delete this', 'why?']), 'para': f'{R.randrange(1, 2 ** 31):08X}', 'parent': None, 'done': False}; j = min(len(d.t) - 1, i + R.randint(0, 9)); d.c.append(c); d.t[i][3].append(c['id']); d.t[j][4].append(c['id'])
            if R.random() < .3:
                c2 = {**c, 'id': len(d.c), 'by': me(), 'text': R.choice(['OK', 'done']), 'parent': c['id'], 'para': f'{R.randrange(1, 2 ** 31):08X}'}; d.c.append(c2); d.t[i][3].append(c2['id']); d.t[j][4].append(c2['id'])
        else: R.choice(d.c)['done'] = True
    return d
def make_case(R, folder):
    os.makedirs(folder); t = []
    for _ in range(R.randint(1, 4)): t += [[ch, None, None, [], []] for ch in ' '.join(R.choice(['one', 'two', 'big', 'aa', 'the']) for _ in range(R.randint(0, 8))) + '¶']
    base = Doc(t, [])
    for _ in range(R.choice([0, 0, 1, 3])):
        i = R.randrange(len(t)); j = min(len(t) - 1, i + R.randint(0, 6)); c = {'id': len(base.c), 'by': ('Boss', DATES[0]), 'text': R.choice(['OK', 'check']), 'para': f'{R.randrange(1, 2 ** 31):08X}', 'parent': None, 'done': R.random() < .2}; base.c.append(c); t[i][3].append(c['id']); t[j][4].append(c['id'])
    save(base, f'{folder}/base.docx'); done = []
    for i in range(R.randint(2, 4)):
        d = review(R, R.choice(done) if done and R.random() < .6 else base, R.choice(['Author', 'Author', 'Anna', 'Bert'])); done.append(d); save(d, f'{folder}/copy{i}.docx')

# ---- check: a file as {place in the original: ...}
def places(path):
    toks, com, ids = load(path); assert len(ids) == len(set(ids)), 'change id twice'; k = 0; base, ins, dele, notes, seen = [], collections.defaultdict(list), {}, C(), {}
    # a paragraph mark comes after its text, so places count letters and marks
    for t in toks:
        if t[0] in ('s', 'e', 'r'):
            seen.setdefault(t[1], {})[t[0]] = k; continue
        ch, i, d = (t[1], t[3], t[4]) if t[0] == 'c' else ('¶', t[2], t[3])
        if i: ins[k].append((ch, i, d))
        else: base.append(ch); dele[k] = d; k += 1
    resolved = C()
    for c, p in seen.items():
        assert set(p) == {'s', 'e', 'r'}, f'comment without both ends: {com[c]}'; key = (tuple(com[c][:3]), com[c][4], p['s'], p['e'], p['r']); notes[key] += 1; resolved[key] += com[c][5] == '1'
    assert len(seen) == len(com), 'comment without a place'; return base, ins, dele, notes, resolved
def inside(small, big):
    it = iter(big); return all(any(x == y for y in it) for x in small)
def check(folder, notes):
    base, *_ = places(f'{folder}/base.docx'); rb, ri, rd, rc, rr = places(f'{folder}/result.docx'); assert rb == base, 'not the original'; copies = sorted(f for f in os.listdir(folder) if f.startswith('copy')); all_ = [places(f'{folder}/{f}') for f in copies]; marks = 0
    said = lambda f, by, text: any(n['file'] == f and n['author'] == by[0] and n.get('date') == by[1] and text in n['text'] for n in notes); both = {(n['author'], n.get('date')) for n in notes if n['text'].startswith('There is another text')}
    for f, (b, i, d, c, r) in zip(copies, all_):
        assert b == base
        for k, l in i.items():
            assert inside([x[:2] for x in l], [x[:2] for x in ri[k]]), f'{f}: insertion missing at {k}: {l} IN {ri[k]}'; marks += len(l)
            gone = C(x for x in l if x[2]) - C(x for x in ri[k] if x[2])
            for (ch, by, g), n in gone.items(): assert any(x[2] for x in ri[k]) and said(f, g, 'already deleted'), f'{f}: deletion in an insertion missing at {k}: {ch} {g}'
        for k, by in d.items():
            if by: marks += 1; assert rd[k] == by or rd[k] and (said(f, by, 'already deleted')), f'{f}: deletion missing at {k}'
        lost = c - rc; assert not lost, f'{f}: comment missing or somewhere else: {lost}'; lost = r - rr; assert not lost, f'{f}: resolved mark missing: {lost}'
    for k, l in ri.items(): # nothing twice, nothing that nobody wrote
        for by in {x[1] for x in l}:
            n = [len([x for x in i.get(k, []) if x[1] == by]) for b, i, *_ in all_]; have = len([x for x in l if x[1] == by]); assert have == max(n) or by in both and max(n) < have <= sum(n), f'{have} letters by {by} at {k} instead of {max(n)}'
    want = C()
    for _, _, _, c, _ in all_: want |= c
    want |= places(f'{folder}/base.docx')[3]; assert rc == want, f'comments: {rc - want} TOO MANY, {want - rc} MISSING'; return marks
if __name__ == '__main__':
    if sys.argv[1] == 'make':
        for i in range(int(sys.argv[3])): make_case(random.Random(f'{sys.argv[4] if len(sys.argv) > 4 else 1}-{i}'), f'{sys.argv[2]}/{i}')
    else:
        notes = json.load(open(f'{sys.argv[2]}/notes.json')); bad = total = 0
        for i in sorted(notes, key=int):
            try: assert not notes[i].get('error'), notes[i]['error']; total += check(f'{sys.argv[2]}/{i}', notes[i]['notes'])
            except Exception as e:
                bad += 1
                if bad < 7: print('WRONG', i, type(e).__name__, str(e)[:600])
        print(len(notes), 'cases with the same names,', bad, 'wrong;', total, 'changes found again')
