// The small cases of the outside review: every result has to stay as it was when it was checked by hand (tests/review/expected.txt).
// node tests/cases.mjs [name]: compare, and print the differences; SAVE=1 writes the file anew, look at the diff before you commit it
import fs from 'fs'; import { unzipSync, strFromU8 } from 'fflate'; import { open, merge } from '../src/merge.mjs';
const here = new URL('review/', import.meta.url), out = {}, only = process.argv[2];
const tidy = x => x.replace(/ xml:space="preserve"/g, '').replace(/(<w:(?:ins|del)) w:id="\d+"/g, '$1').replace(/2026-12-0(\d)T1\d:00:00Z/g, 'day $1').replace(/ w:(author|date)=/g, ' ');
for (const n of [1, 2, 3]) { const m = await import(new URL(`cases${n}.mjs`, here)); for (const [name, docs] of Object.entries(m.cases)) {
  if (only && !name.includes(only)) continue; let text; const b = docs.map(d => m.doc(...d));
  try { const r = merge(open(b[0], 'original.docx'), b.slice(1).map((x, i) => open(x, `copy${i + 1}.docx`))), z = unzipSync(r.bytes), g = q => z[q] ? strFromU8(z[q]) : '', ids = [...g('word/document.xml').matchAll(/<w:(?:ins|del) w:id="(\d+)"/g)].map(q => q[1]), cs = [...g('word/comments.xml').matchAll(/<w:comment w:id="(\d+)"/g)].map(q => q[1]);
    text = [tidy(g('word/document.xml').replace(/^.*?<w:body>|<w:sectPr\/><\/w:body>.*$/gs, '')), ...[...g('word/comments.xml').matchAll(/<w:comment (.*?)<\/w:comment>/gs)].map(q => 'comment ' + tidy('<' + q[1])), ...[...g('word/commentsExtended.xml').matchAll(/<w15:commentEx [^>]*>/g)].map(q => q[0]), new Set(ids).size === ids.length && new Set(cs).size === cs.length ? '' : 'AN ID IS THERE TWICE', 'counts ' + JSON.stringify(r.stats), ...r.notes.map(q => `list: ${[q.file, q.author, q.text, q.near].join(' | ')}`)].filter(Boolean).join('\n'); }
  catch (e) { text = 'ERROR ' + e.message; } out[name] = text;
} }
const file = new URL('expected.txt', here), all = Object.entries(out).map(([k, v]) => `=== ${k}\n${v}\n`).join('\n');
if (process.env.SAVE) { fs.writeFileSync(file, all); console.log(Object.keys(out).length, 'saved'); process.exit(); }
const want = Object.fromEntries(fs.readFileSync(file, 'utf8').split(/^=== /m).slice(1).map(x => { const i = x.indexOf('\n'); return [x.slice(0, i), x.slice(i + 1).trimEnd()]; })); let bad = 0;
for (const [k, v] of Object.entries(out)) if (v.trimEnd() !== want[k]) { bad++; console.log(`DIFFERENT ${k}\n--- expected\n${want[k]}\n--- now\n${v}\n`); } console.log(Object.keys(out).length, 'small cases,', bad, 'different'); process.exit(bad ? 1 : 0);
