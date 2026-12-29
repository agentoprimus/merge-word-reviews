"""Microsoft's checker (ooxml-validate --json) on r<n> = merged, i<n> = reviewed copy, b<n> = original: which errors are new?"""
import collections, json, sys
d = {f['file']: f for f in json.load(open(sys.argv[1]))['files']}; new = collections.Counter(); where = collections.defaultdict(list); clean = dirty = 0
key = lambda e: (e.get('id'), e.get('part', '').rsplit('/', 1)[-1], (e.get('description') or '')[:230])
for n, f in d.items():
    if n[0] == 'r':
        old = {key(e)[0::2] for k in 'ib' for e in d.get(k + n[1:], {}).get('errors', [])}; bad = [e for e in f['errors'] if key(e)[0::2] not in old]
        if not f['opened']: new['NOT OPENED'] += 1
        clean += not bad; dirty += bool(bad)
        for k in {key(e) for e in bad}: new[k] += 1; where[k].append(n)
    elif not n[0] in 'ib' or not n[1:2].isdigit(): print(n, f['opened'], [key(e) for e in f['errors']][:5])
print('merged files without a new error', clean, '| with', dirty, '| files that had errors before', sum(bool(f['errors']) for n, f in d.items() if n[0] == 'i'))
for k, c in new.most_common(15): print(c, k, where[k][:4])
