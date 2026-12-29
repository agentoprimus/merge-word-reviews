#!/bin/bash
# Breaks the merger on purpose; the checker has to notice every time
cd "$(dirname "$0")/.."; D=$(mktemp -d "${TMP_DIR:-$PWD}/brk.XXXX"); trap 'rm -rf "$D"' EXIT; python3 tests/reviews.py make $D/base 60 7; python3 tests/shared.py make $D/shared 60 7
# The merger's own check is switched off here, so that only the independent checkers can notice; own() leaves it on
one() { local n=$1; mkdir -p $D/$n/src $D/$n/tests; ln -s "$PWD/node_modules" $D/$n/node_modules; cp package.json $D/$n/; cp tests/batch.mjs $D/$n/tests/; python3 - "$D/$n/src/merge.mjs" "$2" "$3" $4 <<'P'
import sys; s=open('src/merge.mjs').read(); s=s.replace('verify(base, b, copies, bytes, notes);','') if not sys.argv[4:] else s; assert s.count(sys.argv[2])>=1, 'not found: '+sys.argv[2]; open(sys.argv[1],'w').write(s.replace(sys.argv[2],sys.argv[3],1))
P
  cp -r $D/base $D/$n/c; cp -r $D/shared $D/$n/s; node $D/$n/tests/batch.mjs $D/$n/c; node $D/$n/tests/batch.mjs $D/$n/s; echo "$n: $(python3 tests/reviews.py check $D/$n/c | tail -1 | cut -d';' -f1) | $(python3 tests/shared.py check $D/$n/s | tail -1 | cut -d';' -f1) | stopped by the own check: $(cat $D/$n/[cs]/notes.json | grep -o 'check of the finished' | wc -l)"; }
one nothing-broken 'const same' 'const  same'  &
one conflict-not-listed 'for (const [by, t] of over) lost(' 'for (const [by, t] of []) lost('  &
one wrong-author ' w:author="${esc(x.author)}"' ' w:author="${esc(x.author.slice(0, 3))}"'  & wait
one reply-loses-parent 't.parent = p && taken.get(p.c.id)' 't.parent = null'  &
one resolved-lost 't.done = true; t.changed = true' 't.changed = false'  &
one order-of-events 'const p = lead(x), q = lead(y);' 'const p = lead(x), q = lead(y); y = [...y].reverse();'  & wait
one insertion-one-letter-later 'if (!by.has(e.at)) by.set(e.at, []); by.get(e.at).push(e);' 'const z = Math.min(p.atoms.length, e.at + 1); if (!by.has(z)) by.set(z, []); by.get(z).push(e);'  &
one paragraph-mark-deletion 'if (plan.markDel) { const raw' 'if (0) { const raw'  &
one same-comment-once 't => x.place && t.place === x.place' 't => true'  & wait
one nothing-taken-once 'if (!fit || !straight)' 'if (1)'  &
one later-letters-lost 'between(there.slice(i), mine.slice(j)); stats' 'between(there.slice(i), []); stats'  &
one deletion-in-insertion-lost 't.gone = g; dels.add(g);' 'dels.add(g);'  & wait
one nothing-broken-own 'const same' 'const  same' own &
one conflict-not-listed-own 'for (const [by, t] of over) lost(' 'for (const [by, t] of []) lost(' own &
one wrong-author-own ' w:author="${esc(x.author)}"' ' w:author="${esc(x.author.slice(0, 3))}"' own & wait
one reply-loses-parent-own 't.parent = p && taken.get(p.c.id)' 't.parent = null' own &
one resolved-lost-own 't.done = true; t.changed = true' 't.changed = false' own &
one order-of-events-own 'const p = lead(x), q = lead(y);' 'const p = lead(x), q = lead(y); y = [...y].reverse();' own & wait
one insertion-one-letter-later-own 'if (!by.has(e.at)) by.set(e.at, []); by.get(e.at).push(e);' 'const z = Math.min(p.atoms.length, e.at + 1); if (!by.has(z)) by.set(z, []); by.get(z).push(e);' own &
one paragraph-mark-deletion-own 'if (plan.markDel) { const raw' 'if (0) { const raw' own &
one same-comment-once-own 't => x.place && t.place === x.place' 't => true' own & wait
one nothing-taken-once-own 'if (!fit || !straight)' 'if (1)' own &
one later-letters-lost-own 'between(there.slice(i), mine.slice(j)); stats' 'between(there.slice(i), []); stats' own &
one deletion-in-insertion-lost-own 't.gone = g; dels.add(g);' 'dels.add(g);' own & wait
wait
