// Merges the tracked changes and comments of several reviewed copies into the original Word document (.docx).
// Rule: every change and every comment of every copy is either in the result or in the list of what was not merged.
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml', W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const unesc = s => s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(lt|gt|quot|apos|amp));/gi, (_, h, d, n) => n ? { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' }[n.toLowerCase()] : String.fromCodePoint(h ? parseInt(h, 16) : +d));
const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export const short = (s, n = 80) => s.length > n ? s.slice(0, n) + '…' : s;

// ---- XML without losing a byte: { n: name with prefix, open: '<w:p …>', c: children, close } or { t: raw text }
export function parse(xml) {
  const root = { n: '', open: '', c: [], close: '' }, stack = [root]; let pos = 0;
  while (pos < xml.length) {
    const lt = xml.indexOf('<', pos), top = stack.at(-1);
    if (lt !== pos) { top.c.push({ t: xml.slice(pos, lt < 0 ? undefined : lt) }); if (lt < 0) break; }
    if (xml[lt + 1] === '!' || xml[lt + 1] === '?') {
      const end = xml.startsWith('<!--', lt) ? '-->' : xml.startsWith('<![CDATA[', lt) ? ']]>' : '>', e = xml.indexOf(end, lt); if (e < 0 || xml.startsWith('<!DOCTYPE', lt)) throw new Error('damaged');
      const raw = xml.slice(lt, e + end.length); top.c.push(end === ']]>' ? { t: esc(raw.slice(9, -3)) } : { raw }); pos = e + end.length; continue;
    }
    const m = /<(\/?)([^\s<>\/]+)((?:[^<>"']|"[^"]*"|'[^']*')*)>/y; m.lastIndex = lt; const x = m.exec(xml); if (!x) throw new Error('damaged'); pos = m.lastIndex;
    if (x[1]) { if (stack.length < 2 || stack.at(-1).n !== x[2]) throw new Error('damaged'); stack.pop().close = x[0]; continue; }
    const node = { n: x[2], open: x[0], c: [], close: '' }; top.c.push(node); if (!x[3].endsWith('/')) stack.push(node);
  }
  if (stack.length > 1) throw new Error('damaged');
  return root;
}
export const write = n => n.t !== undefined ? n.t : n.raw !== undefined ? n.raw : n.open + n.c.map(write).join('') + n.close;
const attr = (n, name) => { const m = n.open.match(new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`)); return m ? unesc(m[1] ?? m[2]) : undefined; };
const setAttr = (n, name, v) => { const re = new RegExp(`(\\s${name}\\s*=\\s*)(?:"[^"]*"|'[^']*')`); n.open = re.test(n.open) ? n.open.replace(re, (_, a) => `${a}"${esc(v)}"`) : n.open.replace(/\s*\/?>$/, e => ` ${name}="${esc(v)}"${e.trim()}`); };
const kid = (n, name) => n?.c.find(x => x.n === name);
const el = (n, attrs, c) => ({ n, open: `<${n}${attrs}>`, c, close: `</${n}>` });
const every = (n, test, out = []) => { for (const x of n.c || []) { if (x.n && test(x.n)) out.push(x); every(x, test, out); } return out; };
const textOf = n => n.t !== undefined ? unesc(n.t) : (n.c || []).map(textOf).join('');

// ---- the file
const dir = p => p.slice(0, p.lastIndexOf('/') + 1), relsPath = p => `${dir(p)}_rels/${p.slice(dir(p).length)}.rels`;
function resolve(base, target) { if (target[0] === '/') return target.slice(1); const out = dir(base).split('/').filter(Boolean); for (const x of target.split('/')) { if (x === '..') out.pop(); else if (x && x !== '.') out.push(x); } return out.join('/'); }
export function open(bytes, name) {
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf) throw new Error(`“${name}” is an old .doc file or has a password. Save it as .docx without a password first.`);
  let files; try { files = unzipSync(bytes); } catch { throw new Error(`“${name}” is not a Word file (.docx), or it is damaged.`); }
  const trees = new Map(), tree = p => { if (!trees.has(p)) { if (!files[p]) return null; try { trees.set(p, parse(strFromU8(files[p]).replace(/^\ufeff/, ''))); } catch { throw new Error(`“${name}” is damaged (${p}).`); } } return trees.get(p); };
  const rels = p => (tree(relsPath(p))?.c.find(x => x.n)?.c || []).filter(x => x.n).map(x => ({ id: attr(x, 'Id'), type: (attr(x, 'Type') || '').replace(/^.*\//, ''), external: attr(x, 'TargetMode') === 'External', path: attr(x, 'TargetMode') === 'External' ? attr(x, 'Target') : resolve(p, attr(x, 'Target') || '') }));
  const main = rels('').find(r => r.type === 'officeDocument')?.path, top = main && tree(main)?.c.find(x => x.n);
  if (!top || top.n.replace(/^.*:/, '') !== 'document') throw new Error(`“${name}” is not a Word document.`);
  if (top.n !== 'w:document' || attr(top, 'xmlns:w') !== W) throw new Error(`“${name}” is saved in an unusual variant of the format (such as “Strict Open XML”). Save it as a normal Word document (.docx) first.`);
  if (!kid(top, 'w:body')) throw new Error(`“${name}” is not a normal Word document (it has no text part).`);
  const mainRels = rels(main), part = type => mainRels.find(r => r.type === type && files[r.path])?.path;
  return { name, files, tree, rels, main, doc: top, body: kid(top, 'w:body'), mainRels, part };
}

// ---- a paragraph as a row of atoms (letters and objects) with events between them
const CHANGE = /^w:(ins|del|moveFrom|moveTo)$/, IGNORE = /^(w:(lastRenderedPageBreak|proofErr|bookmarkStart|bookmarkEnd|permStart|permEnd|annotationRef|rPr|pPr|moveFromRangeStart|moveFromRangeEnd|moveToRangeStart|moveToRangeEnd)|mc:.*RangeStart|.*customXml(Ins|Del|MoveFrom|MoveTo)Range(Start|End))$/;
const LETTER = { 'w:tab': '\t', 'w:br': '\n', 'w:cr': '\n', 'w:noBreakHyphen': '\u2011', 'w:softHyphen': '\u00ad' };
const plainRun = n => n.n === 'w:r';
function atomsOfRun(run) {
  const out = []; for (const x of run.c) {
    if (!x.n || IGNORE.test(x.n)) continue;
    if (x.n === 'w:t' || x.n === 'w:delText') { for (const ch of textOf(x)) out.push({ ch }); continue; }
    if (x.n === 'w:commentReference') { out.push({ ref: attr(x, 'w:id') }); continue; }
    out.push({ ch: LETTER[x.n] || '\ufffc', node: x });
  }
  return out;
}
const before = n => n.c ? /^w:(ins|moveTo)$/.test(n.n) ? '' : /^(w:t|w:delText|m:t)$/.test(n.n) ? textOf(n) : n.c.map(before).join('') : ''; // the text inside an object without the tracked changes
const kindOf = (atom, file) => { // what has to be the same in the original and in a copy
  if (!atom.node) return atom.ch; const n = atom.node; if (n.n === 'w:instrText' || n.n === 'w:delInstrText') return 'field:' + textOf(n).trim(); if (n.n === 'w:br') return 'br' + (attr(n, 'w:type') || ''); if (n.n === 'w:fldChar') return 'fld' + attr(n, 'w:fldCharType'); if (n.n === 'w:sym') return 'sym' + attr(n, 'w:char');
  if (LETTER[n.n]) return n.n; const pics = every({ c: [n] }, x => /:(blip|imagedata)$/.test(x)).map(b => { const id = attr(b, 'r:embed') || attr(b, 'r:id') || attr(b, 'r:link'), r = file.mainRels.find(q => q.id === id); return r && file.files[r.path] ? hash(file.files[r.path]) : r?.path || ''; });
  return `${n.n}:${before(n)}:${pics.join()}`;
};
function hash(b) { let h = 5381; for (let i = 0; i < b.length; i++) h = (h * 33 ^ b[i]) >>> 0; return h + '/' + b.length; }
const who = n => ({ author: attr(n, 'w:author') || '', date: attr(n, 'w:date') });

// Word stores a link as <w:hyperlink> or, when a change touches it, as a field with codes. The codes don't count as text.
export const linkCodes = new WeakSet();
function dropLinkCodes(q) {
  const begin = [], codes = new Set(); let code = null;
  q.atoms.forEach((a, i) => {
    const n = a.node?.n, type = n === 'w:fldChar' && attr(a.node, 'w:fldCharType');
    if (type === 'begin') { code = { at: [i], text: '' }; begin.push(code); } else if (/^w:(instrText|delInstrText)$/.test(n) && begin.length) { begin.at(-1).at.push(i); begin.at(-1).text += textOf(a.node); }
    else if (type === 'separate' && begin.length) begin.at(-1).at.push(i); else if (type === 'end' && begin.length) { const f = begin.pop(); f.at.push(i); if (/^\s*HYPERLINK\b/i.test(f.text)) f.at.forEach(j => codes.add(j)); }
  });
  if (!codes.size) return; const move = []; let k = 0; q.atoms.forEach((a, i) => { move.push(k); if (codes.has(i)) linkCodes.add(a.node); else k++; }); move.push(k);
  q.atoms = q.atoms.filter((_, i) => !codes.has(i)); for (const e of q.events) e.at = move[e.at];
}

// The paragraphs of the body as they were before the tracked changes, and the changes at their places
export function read(file, notes) {
  const paras = [], used = new Set(); let cur = null, row = null;
  const fresh = p => ({ atoms: [], events: [], p, pieces: 1 });
  const lost = (n, what) => { used.add(n); notes.push({ file: file.name, ...who(n), text: what, near: cur ? near(cur) : '' }); };
  const near = q => short(q.atoms.map(a => a.ch).join('').trim(), 60);
  function inline(n, state) {
    for (const x of n.c) {
      if (!x.n) continue;
      if (CHANGE.test(x.n)) { used.add(x); const isDel = /del|moveFrom/.test(x.n), s = { ...state, [isDel ? 'del' : 'ins']: { ...who(x), move: /move/.test(x.n), node: x } }; if (/move/.test(x.n)) cur.moved = true; inline(x, s); continue; }
      if (x.n === 'w:commentRangeStart' || x.n === 'w:commentRangeEnd') { cur.events.push({ at: cur.atoms.length, type: x.n === 'w:commentRangeStart' ? 'start' : 'end', id: attr(x, 'w:id') }); continue; }
      if (IGNORE.test(x.n)) continue;
      if (x.n === 'w:r') {
        const rPr = kid(x, 'w:rPr'); for (const ch of every({ c: rPr ? [rPr] : [] }, m => m === 'w:rPrChange')) lost(ch, 'formatting change');
        for (const a of atomsOfRun(x)) {
          if (a.ref !== undefined) { cur.events.push({ at: cur.atoms.length, type: 'ref', id: a.ref }); continue; }
          if (state.ins) { cur.events.push({ at: cur.atoms.length, type: 'ins', by: state.ins, gone: state.del, ch: a.ch, node: a.node, rPr, run: x }); continue; }
          cur.atoms.push({ ...a, kind: kindOf(a, file), rPr, del: state.del, inside: state.inside });
        }
        continue;
      }
      if (x.n === 'm:oMath' || x.n === 'm:oMathPara') { const a = { ch: '\ufffc', node: x, kind: 'math:' + before(x) }; if (state.ins) cur.events.push({ at: cur.atoms.length, type: 'ins', by: state.ins, gone: state.del, ch: a.ch, node: x, block: true }); else cur.atoms.push({ ...a, del: state.del, block: true }); continue; }
      const had = cur.atoms.length, from = cur.events.length; inline(x, { ...state, inside: true }); // link, content control, field
      const first = cur.events.slice(from).find(e => e.type === 'ins'), what = { 'w:hyperlink': 'address of an inserted link', 'w:sdt': 'content control around inserted text', 'w:fldSimple': 'inserted field (its text is in the result)' }[x.n];
      if (what && first && cur.atoms.length === had) notes.push({ file: file.name, author: first.by.author, date: first.by.date, near: near(cur), text: what + (x.n === 'w:hyperlink' ? `: “${short(file.mainRels.find(q => q.id === attr(x, 'r:id'))?.path || '#' + (attr(x, 'w:anchor') || ''), 200)}”` : '') });
    }
  }
  function paragraph(p) {
    if (!cur) cur = fresh(p); cur.p = p;
    const pPr = kid(p, 'w:pPr'), mark = kid(pPr, 'w:rPr'), ins = kid(mark, 'w:ins') || kid(mark, 'w:moveTo'), del = kid(mark, 'w:del') || kid(mark, 'w:moveFrom');
    for (const c of every({ c: pPr ? [pPr] : [] }, m => /^w:(pPrChange|rPrChange|numberingChange|sectPrChange)$/.test(m))) lost(c, c.n === 'w:pPrChange' ? 'change of paragraph settings' : 'formatting change');
    inline(p, {});
    if (ins) { used.add(ins); if (del) used.add(del); cur.events.push({ at: cur.atoms.length, type: 'break', by: who(ins), gone: del && who(del), pPr }); cur.pieces++; return; } // after “reject all” it is one paragraph with the next one
    if (del) { used.add(del); cur.markDel = who(del); }
    paras.push(cur); cur = null;
  }
  // An inserted paragraph right before a table or at the end of a cell has no next paragraph there. It goes to the end of the paragraph before it.
  function settle(prev) {
    if (!cur) return; const q = cur, last = q.events.findLastIndex(e => e.type === 'break'); cur = null;
    if (!q.atoms.length && prev) { const [end] = q.events.splice(last, 1), set = n => (kid(n, 'w:pPr')?.c || []).filter(x => x.n && x.n !== 'w:rPr' && x.n !== 'w:pPrChange').map(write).join('');
      if (set(q.p) !== set(prev.p)) notes.push({ file: file.name, author: end.by.author, date: end.by.date, text: 'settings of an inserted paragraph before a table or at the end of a table cell', near: near(q) });
      const gone = end.gone || prev.markDel; prev.markDel = undefined; for (const e of [{ ...end, gone, pPr: kid(prev.p, 'w:pPr') }, ...q.events]) prev.events.push({ ...e, at: prev.atoms.length }); return; }
    const by = q.events[last].by, say = text => notes.push({ file: file.name, author: by.author, date: by.date, text, near: near(q) });
    if (q.atoms.length) { q.events.splice(last, 1); paras.push(q); say('inserted paragraph break before a table or at the end of a table cell'); return; }
    say(`inserted paragraph before a table or in a table cell: “${short(q.events.filter(e => e.type === 'ins').map(e => e.ch).join(''), 200)}”`);
  }
  function blocks(n) {
    let prev = null;
    for (const x of n.c) {
      if (!x.n) continue;
      if (x.n === 'w:p') { paragraph(x); if (!cur) prev = paras.at(-1); continue; }
      if (x.n === 'w:tbl') { settle(prev); blocks(x); prev = null; continue; }
      if (x.n === 'w:tr') {
        const pr = kid(x, 'w:trPr'), ins = kid(pr, 'w:ins'), del = kid(pr, 'w:del');
        if (ins) { const text = short(every(x, m => m === 'w:t').map(textOf).join(' '), 200); lost(ins, `inserted table row: “${text}”`); for (const y of every(x, m => CHANGE.test(m))) if (!used.has(y)) { const a = who(y), o = who(ins); if (a.author !== o.author || a.date !== o.date) lost(y, `${/del|From/.test(y.n) ? 'deletion' : 'insertion'} in an inserted table row: “${short(textOf(y), 200)}”`); used.add(y); } continue; }
        if (del) lost(del, `deleted table row: “${short(every(x, m => m === 'w:t' || m === 'w:delText').map(textOf).join(' '), 200)}”`);
      }
      if (x.n === 'w:commentRangeStart' || x.n === 'w:commentRangeEnd') { (paras.between ||= []).push({ before: paras.length, type: x.n === 'w:commentRangeStart' ? 'start' : 'end', id: attr(x, 'w:id') }); continue; }
      if (x.n === 'w:pPr' || x.n === 'w:sectPr') continue;
      if (every(x, m => m === 'w:p').length) { if (cur && !cur.atoms.length && prev) settle(prev); prev = null; }
      if (x.n === 'w:sdt') { const ps = every(x, m => m === 'w:p'), marks = ps.map(p => kid(kid(kid(p, 'w:pPr'), 'w:rPr'), 'w:ins')); if (ps.length && marks.every(Boolean)) notes.push({ file: file.name, ...who(marks[0]), text: 'content control around inserted paragraphs', near: '' }); }
      blocks(x);
    }
    if (/^w:(body|tc)$/.test(n.n) || (cur && !cur.atoms.length && prev)) settle(prev);
  }
  blocks(file.body);
  for (const q of paras) dropLinkCodes(q);
  // Comment ranges between paragraphs go to the start of the next or the end of the last one
  for (const b of paras.between || []) { const next = paras[b.before], last = paras[b.before - 1]; if (b.type === 'start' && next) next.events.unshift({ ...b, at: 0 }); else if (last) last.events.push({ ...b, at: last.atoms.length }); else if (next) next.events.unshift({ ...b, at: 0 }); }
  return { paras, used };
}

// Which paragraph of the original belongs to which paragraph of the copy (longest common sequence of texts)
function align(a, b) {
  if (a.length * b.length > 4e6) return alignLong(a, b);
  const pair = new Array(a.length).fill(-1); let s = 0, ea = a.length, eb = b.length;
  while (s < ea && s < eb && a[s] === b[s]) { pair[s] = s; s++; } while (ea > s && eb > s && a[ea - 1] === b[eb - 1]) { ea--; eb--; pair[ea] = eb; }
  const n = ea - s, m = eb - s; if (!n || !m) return pair;
  {
    const w = m + 1, len = new Uint32Array((n + 1) * w); for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) len[i * w + j] = a[s + i] === b[s + j] ? len[(i + 1) * w + j + 1] + 1 : Math.max(len[(i + 1) * w + j], len[i * w + j + 1]);
    for (let i = 0, j = 0; i < n && j < m;) { if (a[s + i] === b[s + j]) { pair[s + i] = s + j; i++; j++; } else if (len[(i + 1) * w + j] >= len[i * w + j + 1]) i++; else j++; }
  }
  return pair;
}

// Long documents: first the paragraphs whose text exists only once, then the parts between them
function alignLong(a, b) {
  const pair = new Array(a.length).fill(-1); let s = 0, ea = a.length, eb = b.length;
  while (s < ea && s < eb && a[s] === b[s]) { pair[s] = s; s++; } while (ea > s && eb > s && a[ea - 1] === b[eb - 1]) { ea--; eb--; pair[ea] = eb; }
  const once = (l, from, to) => { const m = new Map(); for (let i = from; i < to; i++) m.set(l[i], m.has(l[i]) ? -1 : i); return m; }, ua = once(a, s, ea), ub = once(b, s, eb), tails = [], back = [];
  for (let i = s; i < ea; i++) { const j = ub.get(a[i]); if (ua.get(a[i]) !== i || !(j >= 0)) continue; let lo = 0, hi = tails.length; while (lo < hi) { const mid = (lo + hi) >> 1; if (back[tails[mid]].j < j) lo = mid + 1; else hi = mid; } back[i] = { j, before: lo ? tails[lo - 1] : -1 }; tails[lo] = i; }
  const fixed = []; for (let i = tails.length ? tails.at(-1) : -1; i >= 0; i = back[i].before) fixed.unshift([i, back[i].j]); if (!fixed.length) return pair;
  let i = s, j = s; for (const [x, y] of [...fixed, [ea, eb]]) { align(a.slice(i, x), b.slice(j, y)).forEach((q, z) => { if (q >= 0) pair[i + z] = j + q; }); if (x < ea) pair[x] = y; i = x + 1; j = y + 1; }
  return pair;
}

const same = (x, y) => x.author === y.author && (x.date || '') === (y.date || '');
// Where each comment is: its sign and the two ends of the marked text; null if the sign is in a paragraph that isn't in the original
const places = (paras, index) => { const m = new Map(), all = new Map(); paras.forEach((p, j) => { const i = index(j); for (const e of p.events) if (e.id !== undefined && !e.by) { if (!all.has(e.id)) all.set(e.id, {}); all.get(e.id)[e.type] ??= i === undefined ? '?' : `${i}/${e.at}`; } }); for (const [id, x] of all) if (x.ref) m.set(id, x.ref === '?' ? null : `${x.ref} ${x.start} ${x.end}`); return m; };
const textsOf = ps => ps.map(p => p.atoms.map(a => a.kind).join('\u0001'));
const signature = (c, all) => { const own = x => `${x.author}\0${x.date || ''}\0${x.text}`, parent = c.ex?.parent && [...all.values()].find(y => y.paraId === c.ex.parent); return own(c) + (parent ? '\0\0' + own(parent) : ''); };
const valueOf = t => t.type === 'break' ? 'break' : t.node ? t.node.n + textOf(t.node) : t.ch, stampOf = by => `${by.author}\0${by.date || ''}`;
// The text of headers, footers and notes before the tracked changes, without the results of fields such as page numbers
const quietText = tree => every(tree, n => n === 'w:p').map(p => { let depth = 0, s = ''; const go = n => { if (/^w:(ins|moveTo|fldSimple)$/.test(n.n) || (n.n === 'w:p' && n !== p)) return; if (n.n === 'w:fldChar') { const t = attr(n, 'w:fldCharType'); depth += t === 'begin' ? 1 : t === 'end' ? -1 : 0; } else if (/^w:(t|delText)$/.test(n.n)) { if (depth <= 0) s += textOf(n); } else n.c?.forEach(go); }; go(p); return s.trim(); }).filter(Boolean);
const PLACE = { header: 'a header', footer: 'a footer', footnotes: 'a footnote', endnotes: 'an endnote' };
const stamp = x => ` w:author="${esc(x.author)}"${x.date ? ` w:date="${esc(x.date)}"` : ''}`;

export function merge(original, copies) {
  const notes = [], base = original, own = [], b = read(base, own);
  const touched = every(base.doc, n => CHANGE.test(n) || /^w:(cellIns|cellDel|cellMerge)$/.test(n)); if (touched.length) throw new Error(`The original “${base.name}” has tracked changes itself. Accept or reject them there first, or choose the version that you sent out.`);
  let annotation = every(base.doc, n => /^w:/.test(n)).reduce((a, n) => Math.max(a, +attr(n, 'w:id') || 0), 0); const nextId = () => ++annotation;
  const declared = new Map([...base.doc.open.matchAll(/xmlns:([\w-]+)\s*=\s*["']([^"']*)/g)].map(m => [m[1], m[2]]));
  const styles = new Set(every(base.tree(base.part('styles') || '') || { c: [] }, n => n === 'w:style').map(n => attr(n, 'w:styleId')));
  const numbering = f => { const t = f.tree(f.part('numbering') || ''), map = new Map(); if (t) for (const n of every(t, x => x === 'w:num')) { const abs = attr(kid(n, 'w:abstractNumId'), 'w:val'); map.set(attr(n, 'w:numId'), every(t, x => x === 'w:abstractNum').filter(x => attr(x, 'w:abstractNumId') === abs).map(x => every(x, y => /^w:(numFmt|lvlText)$/.test(y)).map(y => attr(y, 'w:val')).join()).join()); } return map; }, baseNum = numbering(base);
  // A copy of XML from another file, without anything that the target can't know
  function foreign(n, names, sourceRoot) {
    if (n.t !== undefined) return n; if (n.raw !== undefined) return null; const known = p => names.has(p) && (!sourceRoot || !sourceRoot.has(p) || sourceRoot.get(p) === names.get(p)), pre = n.n.includes(':') ? n.n.split(':')[0] : ''; if (pre && !known(pre)) return null;
    const open = n.open.replace(/\s([\w-]+):([\w-]+)\s*=\s*("[^"]*"|'[^']*')/g, (all, p, name) => p === 'xmlns' || p === 'xml' || (known(p) && !/^rsid/.test(name)) ? all : '');
    return { n: n.n, open, c: n.c.map(x => foreign(x, names, sourceRoot)).filter(Boolean), close: n.close };
  }

  const plans = b.paras.map(p => ({ at: [], del: [], markDel: null }));
  const stats = copies.map(c => ({ file: c.name, inserted: 0, deleted: 0, comments: 0, resolved: 0, twice: 0 })), makers = new Map(), made = (author, ci) => makers.set(author, (makers.get(author) || new Set()).add(ci));
  const incoming = []; // comments to add
  // Every comment that is or will be in the result. Two comments are the same one if author, date, text, parent and place are the same.
  const baseComments = commentsOf(base), basePlaces = places(b.paras, j => j), known = [...baseComments.values()].map(c => ({ id: c.id, paraId: c.paraId, sig: signature(c, baseComments), place: basePlaces.get(c.id), c, base: true, done: !!c.ex?.done })); let commentId = known.reduce((a, x) => Math.max(a, +x.id || 0), -1);
  const text = textsOf, baseText = text(b.paras), quote = p => short(p.atoms.map(a => a.ch).join('').trim(), 60);

  // Puts the insertions of a copy between those that are there. If somebody worked on another person's copy, the same letters are in both and are taken once.
  function weave(there, mine, ci, lost, near) {
    const groups = l => { const m = new Map(); l.forEach((t, i) => { if (t.by) { const k = stampOf(t.by); if (!m.has(k)) m.set(k, []); m.get(k).push(i); } }); return m; }, a = groups(there), b = groups(mine), pairs = new Map();
    for (const [k, y] of b) {
      const x = a.get(k); if (!x) continue; const by = mine[y[0]].by, eq = (i, j) => valueOf(there[i]) === valueOf(mine[j]), n = Math.min(x.length, y.length); let p = 0, q = 0; while (p < n && eq(x[p], y[p])) p++; while (q < n - p && eq(x[x.length - 1 - q], y[y.length - 1 - q])) q++;
      const fit = p + q === n && (by.date || x.length === y.length), add = fit ? [...x.slice(0, p).map((i, z) => [y[z], i]), ...(q ? x.slice(-q).map((i, z) => [y[y.length - q + z], i]) : [])] : [];
      const all = [...pairs, ...add].sort((u, v) => u[0] - v[0]), straight = all.every((u, z) => !z || all[z - 1][1] < u[1]);
      if (!fit || !straight) { lost(by, `There is another text by “${by.author}” with the same time at this place in another copy. Both are in the result: “${short(y.map(j => mine[j].ch || '¶').join(''), 200)}”`, near); continue; }
      for (const [j, i] of add) pairs.set(j, i); if (by.date && x.length !== y.length) lost(by, `“${by.author}” has a longer text with the same time at this place in one copy than in another. The common part is taken once. In this copy: “${short(y.map(j => mine[j].ch || '¶').join(''), 200)}”`, near); if (!by.date) lost(by, `The same text is inserted at the same place under the same name in another copy. It is taken once: “${short(y.map(j => mine[j].ch || '¶').join(''), 200)}”`, near);
    }
    const nodes = new Set(), again = new Set(), dels = new Set(), over = new Map(); mine.forEach((t, j) => { if (!t.by) return; if (pairs.has(j)) again.add(t.by.node || t); else { nodes.add(t.by.node || t); made(t.by.author, ci); if (t.gone) made(t.gone.author, ci); } }); stats[ci].inserted += nodes.size; stats[ci].twice += again.size;
    const lead = l => { let n = 0; while (n < l.length && (l[n].type === 'end' || l[n].type === 'ref')) n++; return n; }, out = []; let i = 0, j = 0;
    const between = (x, y) => { const p = lead(x), q = lead(y); for (const t of [...x.slice(0, p), ...y.slice(0, q), ...x.slice(p), ...y.slice(q)]) out.push(t); };
    for (const [y, x] of [...pairs].sort((u, v) => u[0] - v[0])) {
      between(there.slice(i, x), mine.slice(j, y)); const t = there[x], g = mine[y].gone; i = x + 1; j = y + 1; out.push(t);
      if (g && !t.gone) { t.gone = g; dels.add(g); made(g.author, ci); } else if (g && !same(t.gone, g)) over.set(g, (over.get(g) || '') + (t.ch || '¶'));
    }
    between(there.slice(i), mine.slice(j)); stats[ci].deleted += dels.size;
    for (const [g, t] of over) lost(g, `deleted, but already deleted by somebody else, so it is marked only once: “${short(t, 200)}”`, near);
    return out;
  }

  copies.forEach((copy, ci) => {
    const lost = (by, what, near = '') => notes.push({ file: copy.name, author: by?.author || '', date: by?.date, text: what, near });
    const r = read(copy, notes), root = new Map([...copy.doc.open.matchAll(/xmlns:([\w-]+)\s*=\s*["']([^"']*)/g)].map(m => [m[1], m[2]])), num = numbering(copy);
    for (const n of every(copy.doc, x => CHANGE.test(x) || /^w:(cellIns|cellDel|cellMerge|tblPrChange|trPrChange|tcPrChange|tblGridChange|tblPrExChange|sectPrChange|rPrChange|pPrChange|numberingChange)$/.test(x))) if (!r.used.has(n)) lost(who(n), /Change$/.test(n.n) ? 'formatting change' : /^w:cell/.test(n.n) ? 'change of table cells' : `${/del|From/.test(n.n) ? 'deletion' : 'insertion'} in a text box, an equation or another special place: “${short(textOf(n).split(/\s+/).join(' ').trim(), 200)}”`);
    for (const type of ['header', 'footer', 'footnotes', 'endnotes']) for (const path of new Set(copy.mainRels.filter(q => q.type === type).map(q => q.path))) for (const n of every(copy.tree(path) || { c: [] }, x => CHANGE.test(x))) lost(who(n), `${/del|From/.test(n.n) ? 'deletion' : 'insertion'} in ${PLACE[type]}: “${short(textOf(n), 200)}”`);
    for (const type of Object.keys(PLACE)) { const all = f => [...new Set(f.mainRels.filter(q => q.type === type).map(q => q.path))].flatMap(q => quietText(f.tree(q) || { c: [] })), now = all(copy), was = all(base), gone = was.filter(t => !now.includes(t)), extra = /notes$/.test(type) ? [] : now.filter(t => !was.includes(t)); if ((gone.length || extra.length) && now.join('') !== was.join('')) lost(null, `The text of ${PLACE[type]} differs from the original without a tracked change.${gone.length ? ` In the original: “${short(gone.join(' '), 200)}”.` : ''}${extra.length ? ` In the copy: “${short(extra.join(' '), 200)}”.` : ''}`); }
    const comments = commentsOf(copy), taken = new Map(), pair = align(baseText, text(r.paras)), back = new Map(pair.map((j, i) => [j, i]).filter(([j]) => j >= 0)), where = places(r.paras, j => back.get(j)), free = new Set(known);
    // which comments are already there
    const list = [...comments.values()].map(c => ({ c, sig: signature(c, comments), place: where.get(c.id) })), take = (x, test) => { if (taken.has(x.c.id)) return; for (const t of free) if (t.sig === x.sig && test(t)) { free.delete(t); taken.set(x.c.id, t); return t; } };
    for (const x of list) { const t = take(x, t => x.place && t.place === x.place); if (t && !t.base && !x.c.date) lost(x.c, `The same comment is at the same place in another copy. It is taken once: “${short(x.c.text, 200)}”`); }
    for (const x of list) { take(x, t => t.base); take(x, t => x.c.date && t.c.paraId && t.c.paraId === x.c.paraId); }
    for (const x of list) {
      if (taken.has(x.c.id)) continue; const old = [...free].find(t => t.base && t.c.author === x.c.author && ((t.c.paraId && t.c.paraId === x.c.paraId) || (x.c.date && t.c.date === x.c.date && x.place && t.place === x.place)));
      if (old && old.c.text === x.c.text) { free.delete(old); taken.set(x.c.id, old); continue; }
      if (old) { free.delete(old); lost(x.c, `A comment of the original was changed from “${short(old.c.text, 200)}” to “${short(x.c.text, 200)}”.${x.place ? ' Both are in the result.' : ''}`); }
      if (!x.place) { lost(x.c, `comment: “${short(x.c.text, 300)}”`); continue; }
      const to = { id: String(++commentId), paraId: null, sig: x.sig, place: x.place, c: x.c, done: !!x.c.ex?.done, copy, ci, fresh: true }; known.push(to); incoming.push(to); taken.set(x.c.id, to); stats[ci].comments++; made(x.c.author, ci);
    }
    for (const x of list) {
      const t = taken.get(x.c.id); if (!t) continue; const mine = t.ci === ci, done = !!x.c.ex?.done;
      if (mine && x.c.ex?.parent) { const p = list.find(y => y.c.paraId === x.c.ex.parent); t.parent = p && taken.get(p.c.id); if (!t.parent) lost(x.c, `The comment “${short(x.c.text, 100)}” is a reply, but the comment it answers is not in the result. It is there as a comment of its own.`); }
      if (!mine) { if (done && !t.done) { t.done = true; t.changed = true; stats[ci].resolved++; } else if (!done && t.base && t.c.ex?.done) lost(null, `The comment “${short(t.c.text, 100)}” by ${t.c.author} was opened again. In the result it is resolved.`); }
      if (!mine && !t.base) stats[ci].twice++;
    }
    const away = [...free].filter(t => t.base); if (away.length && away.length === baseComments.size && away.length > 3) lost(null, `The ${away.length} comments of the original are not in this copy. In the result they are still there.`); else for (const t of away) lost(null, `The comment “${short(t.c.text, 200)}” by ${t.c.author} was deleted. In the result it is still there.`);
    // a marked piece of text needs both ends
    const ends = new Map(), every2 = every(copy.doc, n => /^w:commentRange(Start|End)$/.test(n)); r.paras.forEach((p, j) => { if (back.has(j)) for (const e of p.events) if (e.type === 'start' || e.type === 'end') ends.set(e.id, (ends.get(e.id) || new Set()).add(e.type)); });
    const inFile = new Map(); for (const n of every2) { const id = attr(n, 'w:id'); inFile.set(id, (inFile.get(id) || new Set()).add(n.n)); }
    for (const x of list) if (taken.get(x.c.id)?.ci === ci && inFile.get(x.c.id)?.size === 2 && ends.get(x.c.id)?.size !== 2) lost(x.c, `The comment “${short(x.c.text, 100)}” is in the result, but without the mark on the text it belongs to, because a part of that text is not there.`);
    const emitted = new Set();
    r.paras.forEach((p, j) => {
      const i = back.get(j);
      if (i === undefined) {
        const near = quote(p); lost(null, `The text of this paragraph differs from the original without a tracked change${p.events.length || p.atoms.some(a => a.del) || p.markDel ? ', so its changes and comments could not be placed' : ''}: “${short(p.atoms.map(a => a.ch).join(''), 200)}”`, near);
        const groups = new Map(); for (const e of p.events) if (e.type === 'ins') { groups.set(e.by, (groups.get(e.by) || '') + e.ch); if (e.gone) groups.set(e.gone, (groups.get(e.gone) || '') + e.ch); } for (const a of p.atoms) if (a.del) groups.set(a.del, (groups.get(a.del) || '') + a.ch);
        for (const [by, t] of groups) lost(by, `${/del|From/.test(by.node.n) ? 'deleted' : 'inserted'}: “${short(t, 200)}”`, near); for (const e of p.events) if (e.type === 'break') lost(e.by, 'inserted paragraph break', near); if (p.markDel) lost(p.markDel, 'deleted paragraph break', near); return;
      }
      const plan = plans[i], bp = b.paras[i], near = quote(bp);
      if (p.moved) lost(null, 'Moved text is shown as a deletion and an insertion.', near);
      // deletions
      let run = null; const over = new Map(), again = new Set();
      p.atoms.forEach((a, k) => { if (!a.del) { run = null; return; } const old = plan.del[k]; if (old) { if (same(old, a.del)) { run = null; if (old.ci !== ci) again.add(a.del); return; } over.set(a.del, (over.get(a.del) || '') + a.ch); return; } plan.del[k] = Object.assign(a.del, { ci }); if (run !== a.del) stats[ci].deleted++; run = a.del; made(a.del.author, ci); });
      stats[ci].twice += again.size; for (const [by, t] of over) lost(by, `deleted, but already deleted by somebody else, so it is marked only once: “${short(t, 200)}”`, near);
      if (p.markDel) { if (!plan.markDel) { plan.markDel = p.markDel; stats[ci].deleted++; made(p.markDel.author, ci); } else if (!same(plan.markDel, p.markDel)) lost(p.markDel, 'deleted paragraph break, but already deleted by somebody else', near); else stats[ci].twice++; }
      // insertions and comments, in the order of the copy
      const by = new Map(); for (const e of p.events) { if (!by.has(e.at)) by.set(e.at, []); by.get(e.at).push(e); }
      for (const [k, events] of by) {
        const mine = []; for (const e of events) {
          if (e.type === 'ins' || e.type === 'break') { mine.push({ ...e, ci, root, num, near }); continue; }
          const to = taken.get(e.id); if (to?.ci !== ci || emitted.has(e.type + e.id)) continue; if (e.type !== 'ref' && ends.get(e.id)?.size !== 2) continue; emitted.add(e.type + e.id); mine.push({ type: e.type, id: to.id, ci });
        }
        if (mine.length) plan.at[k] = weave(plan.at[k] || [], mine, ci, lost, near);
      }
    });
    pair.forEach((j, i) => { if (j < 0) lost(null, `This paragraph of the original is missing or different in the copy, without a tracked change: “${quote(b.paras[i])}”`); });
  });

  // ---- write the paragraphs
  const wrap = (kind, by, runs) => el(`w:${kind}`, ` w:id="${nextId()}"${stamp(by)}`, runs);
  const cleanRPr = (rPr, root) => { if (!rPr) return []; const c = foreign(rPr, declared, root); c.c = c.c.filter(x => !(x.n === 'w:rStyle' && !styles.has(attr(x, 'w:val'))) && !/^w:(rPrChange|ins|del|moveFrom|moveTo)$/.test(x.n || '')); if (!c.close) return []; return c.c.length ? [c] : []; };
  const say = (e, what) => notes.push({ file: copies[e.ci].name, ...{ author: e.by.author, date: e.by.date }, text: what, near: e.near });
  function insertion(e) {
    const gone = !!e.gone, c = []; let t = ''; const flush = () => { if (t) c.push(el(gone ? 'w:delText' : 'w:t', ' xml:space="preserve"', [{ t: esc(t) }])); t = ''; }, out = [], runs = () => { flush(); if (c.length) out.push(el('w:r', '', [...cleanRPr(e.rPr, e.root), ...c.splice(0)])); };
    for (const q of e.items) {
      if (!q.node) { t += q.ch; continue; } flush(); const n = foreign(q.node, declared, e.root), text = write(q.node);
      if (!n || /<mc:/.test(text) || /\sr:(id|embed|link|pict|dm|lo|qs|cs)\s*=/.test(text) || /^w:(footnoteReference|endnoteReference|object|drawing|pict)$/.test(q.node.n)) { say(e, `inserted ${{ 'w:footnoteReference': 'footnote', 'w:endnoteReference': 'endnote' }[q.node.n] || 'picture or object'}`); continue; }
      if (q.block) { runs(); out.push(n); } else c.push(n);
    }
    runs(); if (!out.length) return []; 
    return [wrap('ins', e.by, gone ? [wrap('del', e.gone, out)] : out)];
  }
  const target = new Map(b.paras.map((q, i) => [q.p, i])), refStyle = ['CommentReference', ...styles].find(x => styles.has(x) && /^CommentReference$/i.test(x));
  function rebuild(p, i) {
    const plan = plans[i], q = b.paras[i]; if (!plan.markDel && !plan.at.some(x => x.length) && !plan.del.some(Boolean)) return [p];
    const before = [], frames = []; let k = 0, line = [], fired = -1;
    function events(out, deep) {
      if (fired === k) return; fired = k; const queue = [];
      for (const t of plan.at[k] || []) { const last = queue.at(-1); if (t.type === 'ins' && last?.type === 'ins' && last.by.node === t.by.node && last.run === t.run && last.gone?.node === t.gone?.node) last.items.push(t); else queue.push(t.type === 'ins' ? { ...t, items: [t] } : t); }
      for (const e of queue) {
        if (e.type === 'ins') out.push(...insertion(e));
        else if (e.type === 'start') out.push({ raw: `<w:commentRangeStart w:id="${e.id}"/>` }); else if (e.type === 'end') out.push({ raw: `<w:commentRangeEnd w:id="${e.id}"/>` });
        else if (e.type === 'ref') out.push({ raw: `<w:r>${refStyle ? `<w:rPr><w:rStyle w:val="${refStyle}"/></w:rPr>` : ''}<w:commentReference w:id="${e.id}"/></w:r>` });
        else if (frames.some(f => !/^w:(hyperlink|smartTag)$/.test(f.node.n))) say(e, 'inserted paragraph break inside a content control or another special place');
        else { // a new paragraph mark: what was written so far becomes a paragraph of its own; a link around it is split in two
          for (let z = frames.length - 1; z >= 0; z--) { const c = frames[z].c.splice(0); if (c.length) (z ? frames[z - 1].c : line).push({ ...frames[z].node, c }); }
          const pPr = e.pPr && foreign(e.pPr, declared, e.root), keep = (pPr?.c || []).filter(x => x.n && !/^w:(rPr|pPrChange|sectPr)$/.test(x.n) && !(x.n === 'w:pStyle' && !styles.has(attr(x, 'w:val'))) && !(x.n === 'w:numPr' && (id => id && id !== '0' && (!baseNum.has(id) || baseNum.get(id) !== e.num.get(id)))(attr(kid(x, 'w:numId') || { open: '' }, 'w:val'))));
          const old = kid(e.pPr, 'w:rPr'), marks = cleanRPr(old, e.root)[0]?.c || [], change = [`<w:ins w:id="${nextId()}"${stamp(e.by)}/>`, ...(e.gone ? [`<w:del w:id="${nextId()}"${stamp(e.gone)}/>`] : [])].map(raw => ({ raw }));
          before.push(el('w:p', '', [el('w:pPr', '', [...keep, el('w:rPr', '', [...change, ...marks])]), ...line.splice(0)]));
          if (kid(e.pPr, 'w:sectPr')) say(e, 'inserted section break (in the result it is a paragraph break)'); if (kid(e.pPr, 'w:numPr') && !keep.some(x => x.n === 'w:numPr')) say(e, 'numbering or bullet of an inserted paragraph');
        }
      }
    }
    function run(n, out, deep) {
      const list = n.c.filter(x => x.n !== 'w:rPr'), rPr = kid(n, 'w:rPr'); let size = 0; for (const x of list) if (x.n && !IGNORE.test(x.n) && !linkCodes.has(x)) size += x.n === 'w:t' || x.n === 'w:delText' ? [...textOf(x)].length : x.n === 'w:commentReference' ? 0 : 1;
      if (size) events(out, deep); let busy = false; for (let z = k; z < k + size; z++) if (plan.del[z] || (z > k && plan.at[z]?.length)) busy = true; if (!busy) { out.push(n); k += size; return; }
      let part = [], t = '', by; const flushText = () => { if (t) part.push(el(by ? 'w:delText' : 'w:t', ' xml:space="preserve"', [{ t: esc(t) }])); t = ''; }, flush = () => { flushText(); if (part.length) { const r = { n: 'w:r', open: n.open, c: [...(rPr ? [rPr] : []), ...part], close: '</w:r>' }; out.push(by ? wrap('del', by, [r]) : r); part = []; } };
      const step = () => { if (plan.at[k]?.length && fired !== k) { flush(); events(out, deep); } if (plan.del[k] !== by) { flush(); by = plan.del[k]; } };
      for (const x of list) {
        if (x.t !== undefined || x.raw !== undefined) continue;
        if (x.n === 'w:t') { for (const ch of textOf(x)) { step(); t += ch; k++; } continue; }
        if (IGNORE.test(x.n) || linkCodes.has(x) || x.n === 'w:commentReference') { flushText(); part.push(x); continue; }
        step(); flushText(); part.push(by && x.n === 'w:instrText' ? { n: 'w:delInstrText', open: x.open.replace('w:instrText', 'w:delInstrText'), c: x.c, close: '</w:delInstrText>' } : x); k++;
      }
      flush();
    }
    function inside(n, out, deep) {
      for (const x of n.c) {
        if (!x.n || IGNORE.test(x.n) && x.n !== 'w:rPr' || /^w:commentRange/.test(x.n)) { if (x.n !== 'w:pPr') out.push(x); continue; }
        if (x.n === 'w:r') { run(x, out, deep); continue; }
        if (x.n === 'm:oMath' || x.n === 'm:oMathPara') { events(out, deep); const by = plan.del[k]; out.push(by ? wrap('del', by, [x]) : x); k++; continue; }
        const filled = every({ c: [x] }, m => m === 'w:t' || m === 'w:r' || m === 'm:oMath').length; if (!filled) { out.push(x); continue; }
        events(out, deep); const c = []; frames.push({ node: x, c }); inside(x, c, true); frames.pop(); if (c.length) out.push({ ...x, c });
      }
    }
    inside(p, line, false); events(line, false); let pPr = kid(p, 'w:pPr');
    if (plan.markDel) { const raw = { raw: `<w:del w:id="${nextId()}"${stamp(plan.markDel)}/>` }; if (!pPr) pPr = el('w:pPr', '', [el('w:rPr', '', [raw])]); else { const r = kid(pPr, 'w:rPr'); if (!pPr.close) pPr = el('w:pPr', '', []); if (r && r.close) pPr = { ...pPr, c: pPr.c.map(x => x === r ? { ...r, c: [raw, ...r.c] } : x) }; else { const c = pPr.c.filter(x => x !== r), at = c.findIndex(x => /^w:(sectPr|pPrChange)$/.test(x.n || '')); c.splice(at < 0 ? c.length : at, 0, el('w:rPr', '', [raw])); pPr = { ...pPr, c }; } } }
    if (k !== q.atoms.length) throw new Error('Internal error: the text of a paragraph got lost. Nothing was saved.');
    return [...before, { ...p, open: p.close ? p.open : p.open.replace(/\s*\/>$/, '>'), close: '</w:p>', c: [...(pPr ? [pPr] : []), ...line] }];
  }
  const blocks = n => n.n ? { ...n, c: n.c.flatMap(x => x.n === 'w:p' && target.has(x) ? rebuild(x, target.get(x)) : x.n === 'w:p' ? [x] : [x.c ? blocks(x) : x]) } : n;
  const body = blocks(base.body), top = { ...base.doc, c: base.doc.c.map(x => x === base.body ? body : x) }, docTree = base.tree(base.main), out = { ...base.files };
  out[base.main] = strToU8('' + docTree.c.map(x => write(x === base.doc ? top : x)).join(''));
  if (incoming.length || known.some(t => t.changed)) addComments(base, out, incoming, known, foreign, notes);
  for (const [a, set] of makers) if (set.size > 1) notes.push({ file: '', author: a, text: `The name “${a}” is used in ${set.size} copies. If these are different people, you can’t tell them apart in the result: ${[...set].map(ci => copies[ci].name).join(', ')}` });
  const bytes = zipSync(out, { level: 6 }); verify(base, b, copies, bytes, notes);
  return { bytes, notes, stats };
}

// Reads the finished file again. Without everybody's changes it has to be the original, and every change of every copy has to be in it or in the list.
function verify(base, b, copies, bytes, notes) {
  const fail = what => { throw new Error(`The check of the finished file failed (${what}). Nothing was saved. Please report this.`); };
  const file = open(bytes, 'result'), r = read(file, []), baseText = textsOf(b.paras); if (textsOf(r.paras).join('\n') !== baseText.join('\n')) fail('the original text is not the same');
  const gaps = p => { const m = new Map(); for (const e of p.events) if (e.by) { if (!m.has(e.at)) m.set(e.at, []); m.get(e.at).push(e); } return m; }, full = t => `${valueOf(t)}\0${stampOf(t.by)}`, count = l => { const m = new Map(); for (const x of l) m.set(x, (m.get(x) || 0) + 1); return m; };
  const theirs = r.paras.map(gaps), claimed = new Set(), rc = commentsOf(file), rp = places(r.paras, j => j), commentKey = (c, all, place) => `${signature(c, all)}\0@${place}`;
  const have = count([...rc.values()].map(c => commentKey(c, rc, rp.get(c.id)))), resolved = count([...rc.values()].filter(c => c.ex?.done).map(c => commentKey(c, rc, rp.get(c.id)))), anywhere = new Set([...rc.values()].map(c => `${c.author}\0${c.date || ''}\0${c.text}`)), baseComments = commentsOf(base), plain = c => `${c.author}\0${c.date || ''}\0${c.text}`, baseHas = new Set([...baseComments.values()].map(plain));
  if (rp.size !== rc.size && [...rc.keys()].some(id => !rp.has(id) && !baseComments.has(id))) fail('a comment has no place');
  for (const c of copies) {
    const q = read(c, []), pair = align(baseText, textsOf(q.paras)), back = new Map(pair.map((j, i) => [j, i]).filter(([j]) => j >= 0)), mine = notes.filter(n => n.file === c.name), listed = (by, test, from = mine) => from.some(n => n.author === by.author && (n.date || '') === (by.date || '') && test(n.text));
    const need = (by, t) => { if (!listed(by, x => x.includes(`“${short(t, 200)}”`))) fail(`a change by ${by.author || 'nobody'}: “${short(t)}”`); }, needBreak = by => { if (!listed(by, x => /paragraph break/.test(x), notes)) fail(`a paragraph break by ${by.author || 'nobody'}`); };
    q.paras.forEach((p, j) => {
      const i = back.get(j), missing = new Map(), miss = (by, ch) => missing.set(by, (missing.get(by) || '') + ch);
      if (i === undefined) { for (const e of p.events) if (e.type === 'ins') { miss(e.by, e.ch); if (e.gone) miss(e.gone, e.ch); } else if (e.type === 'break') needBreak(e.by); for (const a of p.atoms) if (a.del) miss(a.del, a.ch); if (p.markDel) needBreak(p.markDel); for (const [by, t] of missing) need(by, t); return; }
      const w = r.paras[i]; p.atoms.forEach((a, k) => { if (a.del && !(w.atoms[k].del && stampOf(w.atoms[k].del) === stampOf(a.del))) { if (!w.atoms[k].del) fail(`a deletion by ${a.del.author || 'nobody'}`); miss(a.del, a.ch); } });
      if (p.markDel && !(w.markDel && stampOf(w.markDel) === stampOf(p.markDel))) needBreak(p.markDel);
      for (const [k, list] of gaps(p)) { // the insertions of this copy at this place, in the same order
        const there = theirs[i].get(k) || [], exact = new Map(), loose = new Map(), put = (m, t) => m.set(t.gone, (m.get(t.gone) || '') + (t.ch || '¶')); let z = 0;
        for (const t of list) { let y = z; while (y < there.length && full(there[y]) !== full(t)) y++; if (y < there.length) { claimed.add(there[y]); z = y + 1; if (t.gone && !(there[y].gone && stampOf(there[y].gone) === stampOf(t.gone))) put(exact, t); continue; } if (t.type === 'break') needBreak(t.by); else if (!t.node || !listed(t.by, x => /^inserted (picture|footnote|endnote)/.test(x), notes)) fail(`an insertion by ${t.by.author || 'nobody'}: “${short(list.filter(x => x.by.node === t.by.node).map(x => x.ch).join(''))}”`); }
        const all = count(there.filter(t => t.gone).map(t => full(t) + '\0' + stampOf(t.gone))); for (const t of list) if (t.gone) { const key = full(t) + '\0' + stampOf(t.gone), n = all.get(key) || 0; if (n) all.set(key, n - 1); else put(loose, t); }
        // deletions inside insertions: compared place by place, or by number if the same letters are there several times
        const told = m => [...m].every(([by, t]) => listed(by, x => x.includes(`“${short(t, 200)}”`))); if (!told(exact) && !told(loose)) for (const [by, t] of exact) need(by, t);
      }
      for (const [by, t] of missing) need(by, t);
    });
    const all = commentsOf(c), spots = places(q.paras, j => back.get(j)), left = new Map(have), done = new Map(resolved);
    for (const x of all.values()) {
      const key = commentKey(x, all, spots.get(x.id)), n = left.get(key) || 0, told = listed(x, t => t.includes(`“${short(x.text, 100)}”`) || t.includes(`“${short(x.text, 200)}”`) || t.includes(`“${short(x.text, 300)}”`), notes), old = baseHas.has(plain(x)) && anywhere.has(plain(x));
      if (n) left.set(key, n - 1); else if (!told && !old) fail(`a comment by ${x.author || 'nobody'}: “${short(x.text)}”`);
      if (x.ex?.done && n) { const d = done.get(key) || 0; if (d) done.set(key, d - 1); else fail(`the resolved mark of a comment by ${x.author || 'nobody'}`); }
    }
  }
  const both = new Set(notes.filter(n => /^There is another text by/.test(n.text)).map(stampOf)); for (const g of theirs) for (const l of g.values()) for (const t of l) if (!claimed.has(t) && !both.has(stampOf(t.by))) fail(`a text by ${t.by.author || 'nobody'} is there twice`);
}

// ---- comments
export function commentsOf(file) {
  const path = file.part('comments'), map = new Map(); if (!path) return map; const ex = new Map(), p2 = file.part('commentsExtended'); if (p2) for (const e of every(file.tree(p2), n => /(^|:)commentEx$/.test(n))) ex.set(attr(e, 'w15:paraId'), { parent: attr(e, 'w15:paraIdParent'), done: /^(1|true)$/.test(attr(e, 'w15:done') || '') });
  for (const c of every(file.tree(path), n => n === 'w:comment')) { const ps = every(c, n => n === 'w:p'), paraId = ps.length ? attr(ps.at(-1), 'w14:paraId') : undefined; map.set(attr(c, 'w:id'), { id: attr(c, 'w:id'), ...who(c), initials: attr(c, 'w:initials'), text: ps.map(p => every(p, n => n === 'w:t').map(textOf).join('')).join('\n'), paraId, node: c, ex: ex.get(paraId) }); }
  return map;
}
function addComments(base, out, incoming, known, foreign, notes) {
  const root = '_rels/.rels', relPath = relsPath(base.main), rel = parse(strFromU8(out[relPath] || strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'))), list = rel.c.find(x => x.n), types = parse(strFromU8(out['[Content_Types].xml'])), typeList = types.c.find(x => x.n);
  if (!list.close) { list.open = list.open.replace(/\s*\/>$/, '>'); list.close = `</${list.n}>`; }
  function part(type, relType, contentType, open) {
    const have = base.part(type); if (have) { const t = parse(strFromU8(out[have]).replace(/^\ufeff/, '')), top = t.c.find(x => x.n); if (!top.close) { top.open = top.open.replace(/\s*\/>$/, '>'); top.close = `</${top.n}>`; } return { path: have, t, top }; }
    let path = `${dir(base.main)}${type}.xml`; for (let i = 2; out[path]; i++) path = `${dir(base.main)}${type}${i}.xml`; const top = el(open.match(/^<([^\s>]+)/)[1], '', []); top.open = open; const t = { n: '', open: '', close: '', c: [{ raw: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' }, top] };
    let id = 1; const taken = write(rel); while (taken.includes(`"rIdM${id}"`)) id++;
    list.c.push({ raw: `<Relationship Id="rIdM${id}" Type="${relType}" Target="/${path}"/>` }); typeList.c.push({ raw: `<Override PartName="/${path}" ContentType="${contentType}"/>` }); out[relPath] = strToU8(write(rel)); out['[Content_Types].xml'] = strToU8(write(types)); return { path, t, top };
  }
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006', c = part('comments', `${OFFICE}/comments`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml', `<w:comments xmlns:w="${W}" xmlns:mc="${MC}" xmlns:w14="${W14}" mc:Ignorable="w14">`);
  if (!/xmlns:w14=/.test(c.top.open)) { c.top.open = c.top.open.replace(/>$/, ` xmlns:w14="${W14}">`); if (!/xmlns:mc=/.test(c.top.open)) c.top.open = c.top.open.replace(/>$/, ` xmlns:mc="${MC}">`); const ig = attr(c.top, 'mc:Ignorable'); setAttr(c.top, 'mc:Ignorable', ig ? ig + ' w14' : 'w14'); }
  const names = new Map([...c.top.open.matchAll(/xmlns:([\w-]+)\s*=\s*["']([^"']*)/g)].map(m => [m[1], m[2]]));
  const inTree = id => every(c.t, n => n === 'w:comment').find(n => attr(n, 'w:id') === id), needId = t => { if (t.paraId) return; const p = every(inTree(t.id), n => n === 'w:p').at(-1); if (p) { t.paraId = freshId(); setAttr(p, 'w14:paraId', t.paraId); } };
  const usedIds = new Set(Object.entries(out).filter(([p]) => /\.xml$/.test(p)).flatMap(([, v]) => [...strFromU8(v).matchAll(/paraId="([0-9A-F]{8})"/gi)].map(m => m[1].toUpperCase()))); let seed = 0x10000000; const freshId = () => { let x; do x = (++seed).toString(16).toUpperCase().padStart(8, '0'); while (usedIds.has(x)); usedIds.add(x); return x; };
  for (const x of incoming) {
    const sourceTop = every(x.copy.tree(x.copy.part('comments')), n => n === 'w:comments')[0], src = new Map([...sourceTop.open.matchAll(/xmlns:([\w-]+)\s*=\s*["']([^"']*)/g)].map(m => [m[1], m[2]]));
    const n = foreign(x.c.node, names, src); n.open = `<w:comment w:id="${x.id}"${stamp(x.c)}${x.c.initials ? ` w:initials="${esc(x.c.initials)}"` : ''}>`; n.close = '</w:comment>';
    const strip = y => { y.c = y.c.filter(q => { if (/^(w:(drawing|pict|object)|mc:AlternateContent)$/.test(q.n || '')) { notes.push({ file: x.copy.name, author: x.c.author, date: x.c.date, text: `picture in the comment “${short(x.c.text, 100)}”` }); return false; } return true; }); if (y.open) y.open = y.open.replace(/\sr:\w+\s*=\s*("[^"]*"|'[^']*')/g, ''); y.c.forEach(q => q.c && strip(q)); }; strip(n);
    const ps = every(n, y => y === 'w:p'); if (!ps.length) { const p = el('w:p', '', []); n.c.push(p); ps.push(p); } for (const p of ps) { p.open = p.open.replace(/\sw14:(paraId|textId)\s*=\s*("[^"]*"|'[^']*')/g, ''); setAttr(p, 'w14:paraId', freshId()); } x.paraId = attr(ps.at(-1), 'w14:paraId'); c.top.c.push(n);
  }
  const changed = known.filter(t => t.base && t.changed); for (const t of [...changed, ...incoming.map(x => x.parent).filter(Boolean)]) needId(t);
  out[c.path] = strToU8(write(c.t)); const marked = incoming.filter(x => x.c.ex || x.done || x.parent); if (!marked.length && !changed.length) return;
  const e = part('commentsExtended', 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended', 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml', `<w15:commentsEx xmlns:w15="${W15}" xmlns:mc="${MC}" mc:Ignorable="w15">`);
  for (const t of changed) { const old = every(e.t, n => n === 'w15:commentEx').find(n => attr(n, 'w15:paraId') === t.paraId); if (old) setAttr(old, 'w15:done', '1'); else e.top.c.push({ raw: `<w15:commentEx w15:paraId="${t.paraId}" w15:done="1"/>` }); }
  for (const x of marked) e.top.c.push({ raw: `<w15:commentEx w15:paraId="${x.paraId}"${x.parent?.paraId ? ` w15:paraIdParent="${x.parent.paraId}"` : ''} w15:done="${x.done ? 1 : 0}"/>` });
  out[e.path] = strToU8(write(e.t));
}
