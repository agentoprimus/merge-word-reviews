// Merges every case that reviews.py has made: node batch.mjs <dir>
import fs from 'fs'; import { open, merge } from '../src/merge.mjs';
const d = process.argv[2], all = {}; for (const i of fs.readdirSync(d).filter(x => /^\d+$/.test(x))) { const get = f => open(new Uint8Array(fs.readFileSync(`${d}/${i}/${f}`)), f); try { const r = merge(get('base.docx'), fs.readdirSync(`${d}/${i}`).filter(f => /^copy/.test(f)).sort().map(get)); fs.writeFileSync(`${d}/${i}/result.docx`, r.bytes); all[i] = { notes: r.notes, stats: r.stats }; } catch (e) { all[i] = { error: e.stack.slice(0, 300) }; } }
fs.writeFileSync(`${d}/notes.json`, JSON.stringify(all));
