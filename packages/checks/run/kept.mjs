import { mkdtempSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { joinedTypes } from '../../server/src/public.ts'
import { bare, inWords } from '../src/engines/kept-parts.ts'
import { judged } from '../src/engines/single-edits.data.ts'
import { keptBy } from '../src/engines/single-edits.ts'
import { gained, validate } from './valid.mjs'

// node packages/checks/run/kept.mjs [xlsx|pptx|docx] [WORD IN THE PATH] [--valid]    (FOLDER=/another/folder/, NAMES=no prints counts only and never asks the validator, because it reads copies and such files may not be copied, SHOWN=40, --valid also asks Microsoft's validator, EACH=10 takes every tenth file)
// Opens every public Office file in reference/, makes one small edit of each kind, writes it, and names every part and element that changed and that the edit may not change.
const root = fileURLToPath(new URL('../../../', import.meta.url)), given = process.argv.slice(2), asksValid = given.includes('--valid') && process.env.NAMES !== 'no', [ending = '', word = ''] = given.filter((a) => a !== '--valid'), names = process.env.NAMES !== 'no', folder = process.env.FOLDER ?? join(root, 'reference'), kinds = { xlsx: 'spreadsheet', xlsm: 'spreadsheet', xltx: 'spreadsheet', pptx: 'deck', potx: 'deck', docx: 'document', dotx: 'document' }
const types = new Map((await joinedTypes(new URL('../../draw/fonts/', import.meta.url))).map((t) => [t.name, t])), all = new Map(), why = new Map()
const files = readdirSync(folder, { recursive: true, encoding: 'utf8' }).filter((p) => kinds[p.slice(p.lastIndexOf('.') + 1)] !== undefined && (ending === '' || p.endsWith(`.${ending}`)) && p.includes(word) && !/(?:^|\/)(?:node_modules|\.git)\/|(?:^|\/)~\$/.test(p) && statSync(join(folder, p)).isFile()).sort().filter((_, i) => i % Number(process.env.EACH ?? 1) === 0)
const add = (key, file) => { const its = all.get(key) ?? { files: new Set(), n: 0 }; its.n++; its.files.add(file); all.set(key, its) }
const asked = asksValid ? { before: mkdtempSync(join(tmpdir(), 'kept-')), after: mkdtempSync(join(tmpdir(), 'kept-')), files: new Map() } : undefined
let opened = 0, tried = 0, bad = 0
for (const [i, path] of files.entries()) {
  const file = names ? path : `file ${i + 1}`
  let kept
  try { kept = keptBy(types.get(kinds[path.slice(path.lastIndexOf('.') + 1)]), new Uint8Array(readFileSync(join(folder, path))), basename(path)) } catch (error) { kept = `threw ${names ? error.message : error.name}`; if (error.name !== 'NotAnOfficeFile') { bad++; add(`THREW ${names ? String(error.stack).split('\n').slice(0, 2).join(' ') : error.name}`, file) } }
  if (typeof kept === 'string') { why.set(kept, (why.get(kept) ?? 0) + 1); continue }
  opened++
  for (const [n, { touching, lost: changes, faults, written }] of kept.entries()) {
    const lost = changes.filter((one) => !judged.some((j) => j.file === basename(path) && j.element.test(bare(one.element))))
    if (asked !== undefined) {
      const its = `${i}-${n}${path.slice(path.lastIndexOf('.'))}`
      writeFileSync(join(asked.before, its), readFileSync(join(folder, path)))
      writeFileSync(join(asked.after, its), written)
      asked.files.set(its, { file, touching })
    }
    tried++
    if (lost.length + faults.length > 0) bad++
    for (const says of new Set(inWords(lost, false).map((s) => s.replace(/^\d+ x /, '')))) add(`${touching}: ${says}`, file)
    for (const f of faults) add(`${touching}: FAULT ${f.kind} ${names ? `${f.place} ${f.message}` : ''}`, file)
  }
}
if (asked !== undefined) {
  const before = new Map((await validate(asked.before)).map((f) => [f.file, f])), after = await validate(asked.after)
  if (after.length !== asked.files.size) { bad++; add(`The validator read ${after.length} of ${asked.files.size} files`, '') }
  for (const f of after) {
    const { file, touching } = asked.files.get(f.file.replace(/^.*\//, '')) ?? { file: f.file, touching: '' }, was = before.get(f.file)
    const faults = f.broken === undefined ? gained(f, was ?? {}) : was?.broken === undefined ? [{ rule: f.broken, part: '' }] : []
    if (faults.length > 0) bad++
    for (const { rule, part } of faults) add(`${touching}: MICROSOFT ${rule} in ${names ? part : 'a part'}`, file)
  }
  for (const made of [asked.before, asked.after]) rmSync(made, { recursive: true })
}
for (const [key, { files: its, n }] of [...all].sort(([, a], [, b]) => b.files.size - a.files.size).slice(0, Number(process.env.SHOWN ?? 80))) console.log(`${its.size} files ${n} x  ${key}   ${names ? [...its].slice(0, 2).join(', ') : ''}`)
if (names) for (const [reason, n] of [...why].sort((a, b) => b[1] - a[1]).slice(0, 30)) console.log(`   not opened, ${n} files: ${reason.slice(0, 160)}`)
console.log(`kept: ${opened} of ${files.length} files opened, ${tried} times written, ${bad} with something lost or a new fault`)
process.exitCode = bad === 0 && opened > 0 ? 0 : 1
