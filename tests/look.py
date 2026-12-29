import json,glob,re,collections,sys
g=collections.defaultdict(list)
for f in glob.glob('*.json'):
    j=json.load(open(f))
    for n in j['notes']:
        for k in ('differs from','missing or different','special place','comment:','The comment'):
            if k in n['text']: g[k].append((f,j['f'].split('/')[-1],n['author'],n['text'][:170],n.get('near','')[:40]))
for k,v in g.items():
    c=collections.Counter(x[1] for x in v); print('==',k,len(v),'in',len(c),'files:',c.most_common(8))
    for x in v[:7]: print('    ',x)
