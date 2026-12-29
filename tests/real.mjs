// Real files: makes the original of a reviewed file by rejecting everything, merges the file into it, and compares.   node real.mjs <list of files> <out dir> [part/parts]
import fs from 'fs'; import path from 'path'; import { zipSync, strToU8 } from 'fflate'; import { open, merge, parse, write } from '../src/merge.mjs';
const [, , list, out, part = '0/1'] = process.argv, [pi, pn] = part.split('/').map(Number); fs.mkdirSync(out, { recursive: true });
const el = (n, name) => n?.c?.find(x => x.n === name);
export function reject(file) {
  let carry = null; const fix = n => n.n === 'w:delText' ? { ...n, n: 'w:t', open: n.open.replace('w:delText', 'w:t'), close: n.close && '</w:t>' } : n.n === 'w:delInstrText' ? { ...n, n: 'w:instrText', open: n.open.replace('w:delInstrText', 'w:instrText'), close: n.close && '</w:instrText>' } : n;
  const go = n => { if (!n.c) return [n]; if (/^w:(ins|moveTo|comment(RangeStart|RangeEnd|Reference)|move(From|To)Range(Start|End)|\w+Change)$/.test(n.n)) return []; if (/^w:(del|moveFrom)$/.test(n.n)) return n.c.flatMap(go);
    if (n.n === 'w:tr' && el(el(n, 'w:trPr'), 'w:ins')) return [];
    if (n.n === 'w:p') { const mark = el(el(n, 'w:pPr'), 'w:rPr'), ins = el(mark, 'w:ins') || el(mark, 'w:moveTo'), c = n.c.flatMap(go); if (ins) { carry = [...(carry || []), ...c.filter(x => x.n !== 'w:pPr')]; return []; } const pre = carry || []; carry = null; const p = c.filter(x => x.n === 'w:pPr'), rest = c.filter(x => x.n !== 'w:pPr'); return [{ ...n, open: n.close ? n.open : n.open.replace(/\s*\/>$/, '>'), close: '</w:p>', c: [...p, ...pre, ...rest] }]; }
    return [fix({ ...n, c: n.c.flatMap(go) })]; };
  const files = { ...file.files }, t = file.tree(file.main), keep = Object.keys(files).filter(f => !/comments/i.test(f)), o = Object.fromEntries(keep.map(f => [f, files[f]])); o[file.main] = strToU8(t.c.map(x => write(go(x)[0])).join(''));
  for (const f of keep.filter(f => /\.rels$/.test(f) || f === '[Content_Types].xml')) { const x = parse(new TextDecoder().decode(files[f])), top = x.c.find(y => y.n); top.c = top.c.filter(y => !/comments/i.test(y.open || '')); o[f] = strToU8(write(x)); } return zipSync(o);
}
const count = {}, add = k => { count[k] = (count[k] || 0) + 1; }; let slow = 0;
fs.readFileSync(list, 'utf8').split('\n').filter(Boolean).forEach((f, i) => {
  if (i % pn !== pi) return; const t = Date.now(); let step = 'open';
  try { const bytes = new Uint8Array(fs.readFileSync(f)), file = open(bytes, path.basename(f)); step = 'reject'; const base = reject(file); step = 'merge'; const r = merge(open(base, 'original.docx'), [file]); const two = merge(open(base, 'original.docx'), [file, open(bytes, 'again.docx')]), size = x => { const f = open(x.bytes, 'x'); return new TextDecoder().decode(f.files[f.main]).replace(/<[^>]*>/g, '').length; }; if (size(two) !== size(r)) { add('TWICE DIFFERS'); console.log('! twice', f, size(r), size(two)); } fs.writeFileSync(`${out}/${i}.docx`, r.bytes); fs.copyFileSync(f, `${out}/${i}.in.docx`); fs.writeFileSync(`${out}/${i}.base.docx`, base); fs.writeFileSync(`${out}/${i}.json`, JSON.stringify({ f, ...r, bytes: 0 }));
    add('merged'); if (r.notes.length) add('with notes'); const s = r.stats[0]; count.inserted = (count.inserted || 0) + s.inserted; count.deleted = (count.deleted || 0) + s.deleted; count.comments = (count.comments || 0) + s.comments; for (const n of r.notes) add('note: ' + n.text.replace(/[“:].*/s, '').slice(0, 60)); } catch (e) { add(`${step}: ${e.message.replace(/“[^”]*”/g, '“…”').slice(0, 110)}`); if (step !== 'open') console.log('!', f.split('/').slice(-2).join('/'), step, e.message.slice(0, 160), e.message.startsWith('The check') || /tracked changes itself/.test(e.message) ? '' : e.stack.split('\n')[1]); }
  slow = Math.max(slow, Date.now() - t);
});
console.log(JSON.stringify(count, null, 1), 'slowest', slow, 'ms');
