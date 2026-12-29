// “Reject all” of read() against files in which Word rejected the changes: node gate1.mjs <folder>
import fs from 'fs'; import path from 'path'; import { open, read } from '../src/merge.mjs';
const all = []; const walk = d => { for (const f of fs.readdirSync(d, { withFileTypes: true })) f.isDirectory() ? walk(path.join(d, f.name)) : /\.docx$/.test(f.name) && all.push(path.join(d, f.name)); }; walk(process.argv[2]);
const view = f => { const n = [], x = open(new Uint8Array(fs.readFileSync(f)), path.basename(f)), r = read(x, n); return { t: r.paras.map(p => p.atoms.map(a => a.kind).join('')), n, r }; };
let pairs = 0, same = 0; for (const f of all.filter(f => /reject/i.test(f))) {
  const b = path.basename(f), base = [b.replace(/[-_ ]?reject(ed|[-_ ]all)?(?=\.docx)/i, ''), b.replace(/[-_ ]?reject(ed|[-_ ]all).*(?=\.docx)/i, ''), b.replace(/-word\w*-rejected/i, '')].map(x => all.find(g => g !== f && path.dirname(g) === path.dirname(f) && path.basename(g) === x)).find(Boolean);
  if (!base) { console.log('no partner', path.relative(process.argv[2], f)); continue; } pairs++;
  try { const a = view(base), c = view(f), A = a.t.join('\n'), C = c.t.join('\n'); if (A === C) { same++; continue; } let i = 0; while (A[i] === C[i]) i++; console.log('DIFF', path.basename(base), a.t.length, 'vs', path.basename(f), c.t.length, 'at', i, JSON.stringify(A.slice(Math.max(0, i - 40), i + 60)), '|', JSON.stringify(C.slice(Math.max(0, i - 40), i + 60)), [...new Set(a.n.map(q => q.text.slice(0, 40)))].slice(0, 5)); } catch (e) { console.log('ERR', b, e.message); }
}
console.log('pairs', pairs, 'same', same);
