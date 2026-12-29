import { open, merge } from './merge.mjs';
import { example } from './example.mjs';
const $ = id => document.getElementById(id), el = (t, txt) => { const e = document.createElement(t); if (txt != null) e.textContent = txt; return e; }, plural = (n, w) => `${n} ${w}${n === 1 ? '' : 's'}`;
let result = null, base = null, copies = [], run = 0;
const say = (m, bad) => { $('msg').textContent = m; $('msg').className = bad ? 'bad' : ''; };
const line = n => `${n.file ? n.file + ': ' : ''}${n.author ? n.author + ', ' : ''}${n.text}${n.near ? ` (in the paragraph “${n.near}”)` : ''}`;
const temporary = f => /^(~\$|\._)/.test(f.name); // Word's lock files
function changed() { run++; result = null; $('result').hidden = true; say(''); $('go').disabled = !base || !copies.length; }
function choose(files) { // dropped files: one goes to the first empty place
  files = [...files].filter(f => !temporary(f)); if (!files.length) return; const set = (id, list) => { const d = new DataTransfer(); for (const f of list) d.items.add(f); $(id).files = d.files; };
  if (!base && files.length === 1) { base = files[0]; set('base', files); } else { copies = files; set('copies', files); } changed();
}
$('base').onchange = e => { base = e.target.files[0] || null; changed(); }; $('copies').onchange = e => { copies = [...e.target.files].filter(f => !temporary(f)); changed(); };
for (const t of ['dragover', 'drop']) addEventListener(t, e => { if (e.target.type === 'file') return; e.preventDefault(); if (t === 'drop') choose(e.dataTransfer.files); });
$('try').onclick = () => { const e = example(), file = ([name, bytes]) => new File([bytes], name); base = null; copies = []; choose([file(e.base)]); choose(e.copies.map(file)); $('go').click(); };
$('go').onclick = async () => {
  changed(); const mine = run; $('go').disabled = true; say('Working…'); await new Promise(r => setTimeout(r, 30));
  try {
    const load = async (f, name = f.name) => { let b; try { b = new Uint8Array(await f.arrayBuffer()); } catch { throw new Error(`The browser could not read “${name}”. Choose it again.`); } return open(b, name); }, used = new Set(), docs = [];
    const original = await load(base); for (const f of copies) { let name = f.name, n = 2; while (used.has(name)) name = `${f.name} (${n++})`; used.add(name); docs.push(await load(f, name)); }
    if (mine !== run) return; const r = merge(original, docs); if (mine !== run) return; result = r; result.name = base.name.replace(/\.(docx|docm)$/i, '') + ' - all reviews' + (/\.docm$/i.test(base.name) ? '.docm' : '.docx'); show();
  } catch (e) { if (mine !== run) return; say(e instanceof TypeError || e instanceof RangeError ? `Sorry, this did not work, and nothing was saved. Please report it: ${e.message}` : e.message, true); } finally { if (mine === run) $('go').disabled = false; }
};
function show() {
  const { stats, notes } = result, t = el('table'), head = el('tr'); for (const h of ['Copy', 'Insertions', 'Deletions', 'Comments', 'Not merged']) head.append(el('th', h)); t.append(head);
  for (const s of stats) { const tr = el('tr'), n = notes.filter(x => x.file === s.file).length; for (const v of [s.file + (s.twice ? ` (${plural(s.twice, 'change')} already in another copy)` : ''), s.inserted, s.deleted, s.comments + (s.resolved ? ` (and ${s.resolved} resolved)` : ''), n]) tr.append(el('td', v)); t.append(tr); }
  $('preview').replaceChildren(t); $('lists').replaceChildren(); const sum = k => stats.reduce((a, s) => a + s[k], 0), nothing = !sum('inserted') && !sum('deleted') && !sum('comments') && !sum('resolved');
  $('done').textContent = nothing ? 'There is nothing to merge' : `${plural(stats.length, 'copy').replace('copys', 'copies')} merged${notes.length ? `, ${plural(notes.length, 'line')} to check` : ''}`;
  if (notes.length) { const d = el('details'), u = el('ul'); d.open = notes.length <= 20; d.append(el('summary', `Not merged or to check: ${notes.length}`), u); for (const n of notes.slice(0, 300)) u.append(el('li', line(n))); if (notes.length > 300) u.append(el('li', `and ${notes.length - 300} more in the saved list`)); $('lists').append(d); }
  $('save').hidden = nothing; $('warn').hidden = nothing; $('savelist').hidden = !notes.length; $('result').hidden = false; say(''); $('result').focus();
}
function save(data, type, name) { const url = URL.createObjectURL(new Blob([data], { type })), a = el('a'); a.href = url; a.download = name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 60000); }
$('save').onclick = () => save(result.bytes, /m$/.test(result.name) ? 'application/vnd.ms-word.document.macroEnabled.12' : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', result.name);
$('savelist').onclick = () => save('\ufeff' + result.notes.map(line).join('\r\n') + '\r\n', 'text/plain', result.name.replace(/\.\w+$/, '') + ' - not merged.txt');
