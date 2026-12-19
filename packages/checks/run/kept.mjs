import { readdirSync, readFileSync, statSync } from 'node:fs'
import { basename, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { joinedTypes } from '../../server/src/public.ts'
import { inWords } from '../src/engines/kept-parts.ts'
import { keptBy } from '../src/engines/single-edits.ts'

// node packages/checks/run/kept.mjs [xlsx|pptx|docx] [WORD IN THE PATH]    (FOLDER=/another/folder/, NAMES=no prints counts only, SHOWN=40)
// Opens every public Office file in reference/, makes one small edit of each kind, writes it, and names every part and element that changed and that the edit may not change.
const root = fileURLToPath(new URL('../../../', import.meta.url)), [ending = '', word = ''] = process.argv.slice(2), names = process.env.NAMES !== 'no', folder = process.env.FOLDER ?? join(root, 'reference'), kinds = { xlsx: 'spreadsheet', xlsm: 'spreadsheet', xltx: 'spreadsheet', pptx: 'deck', potx: 'deck', docx: 'document', dotx: 'document' }
const types = new Map((await joinedTypes(new URL('../../draw/fonts/', import.meta.url))).map((t) => [t.name, t])), all = new Map(), why = new Map()
const files = readdirSync(folder, { recursive: true, encoding: 'utf8' }).filter((p) => kinds[p.slice(p.lastIndexOf('.') + 1)] !== undefined && (ending === '' || p.endsWith(`.${ending}`)) && p.includes(word) && !/(?:^|\/)(?:node_modules|\.git)\/|(?:^|\/)~\$/.test(p) && statSync(join(folder, p)).isFile()).sort()
const add = (key, file) => { const its = all.get(key) ?? { files: new Set(), n: 0 }; its.n++; its.files.add(file); all.set(key, its) }
let opened = 0, tried = 0, bad = 0
for (const [i, path] of files.entries()) {
  const file = names ? path : `file ${i + 1}`
  let kept
  try { kept = keptBy(types.get(kinds[path.slice(path.lastIndexOf('.') + 1)]), new Uint8Array(readFileSync(join(folder, path))), basename(path)) } catch (error) { kept = `threw ${names ? error.message : error.name}`; if (error.name !== 'NotAnOfficeFile') { bad++; add(`THREW ${names ? String(error.stack).split('\n').slice(0, 2).join(' ') : error.name}`, file) } }
  if (typeof kept === 'string') { why.set(kept, (why.get(kept) ?? 0) + 1); continue }
  opened++
  for (const { touching, lost, faults } of kept) {
    tried++
    if (lost.length + faults.length > 0) bad++
    for (const says of new Set(inWords(lost, false).map((s) => s.replace(/^\d+ x /, '')))) add(`${touching}: ${says}`, file)
    for (const f of faults) add(`${touching}: FAULT ${f.kind} ${names ? `${f.place} ${f.message}` : ''}`, file)
  }
}
for (const [key, { files: its, n }] of [...all].sort(([, a], [, b]) => b.files.size - a.files.size).slice(0, Number(process.env.SHOWN ?? 80))) console.log(`${its.size} files ${n} x  ${key}   ${names ? [...its].slice(0, 2).join(', ') : ''}`)
if (names) for (const [reason, n] of [...why].sort((a, b) => b[1] - a[1]).slice(0, 30)) console.log(`   not opened, ${n} files: ${reason.slice(0, 160)}`)
console.log(`kept: ${opened} of ${files.length} files opened, ${tried} times written, ${bad} with something lost or a new fault`)
process.exitCode = bad === 0 && opened > 0 ? 0 : 1
