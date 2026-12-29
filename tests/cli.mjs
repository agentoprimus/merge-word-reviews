// node cli.mjs result.docx original.docx copy1.docx copy2.docx …
import fs from 'fs'; import path from 'path'; import { open, merge } from '../src/merge.mjs';
const [out, ...files] = process.argv.slice(2), [base, ...copies] = files.map(f => open(new Uint8Array(fs.readFileSync(f)), path.basename(f)));
const r = merge(base, copies); fs.writeFileSync(out, r.bytes); console.log(JSON.stringify(r.stats)); for (const n of r.notes) console.log('!', n.file, '|', n.author, '|', n.text, '|', n.near || '');
