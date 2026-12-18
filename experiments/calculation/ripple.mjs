// How many results does one edit change, and how much room would the whole recorded change take?
// Decides whether history can keep the numbers themselves, instead of keeping every old version of the engine.
import fs from 'node:fs'
import { gzipSync } from 'node:zlib'
import { join } from 'node:path'
import { load } from './load.mjs'
import { build, MISSING } from './calc.mjs'
import { randomFrom } from '../random.mjs'

const folder = join(import.meta.dirname, '../../test-files')
const files = fs.readdirSync(folder).filter((f) => f.endsWith('.xlsx') && !f.startsWith('~')).map((f) => join(folder, f))
const path = files.sort((a, b) => fs.statSync(b).size - fs.statSync(a).size)[0]
const workbook = load(path)
workbook.today = Math.floor(Date.parse(`${new Intl.DateTimeFormat('en-CA', { timeZone: 'America/New_York' }).format(new Date(workbook.savedAt))}T00:00:00Z`) / 86_400_000) + 25_569
const book = build(workbook)
book.recalc('saved')
// Before each edit the file is settled: calculating again moves nothing. Otherwise we would count movement that the edit did not cause.
let passes = 0
for (let moved = true; moved && passes < 200; passes++) { const before = book.val.slice(); book.recalc('now'); moved = book.val.some((v, i) => v !== before[i]) }
const start = book.val.slice(), inputs = [], numbers = []
for (let i = 1; i < book.n; i++) if (!book.kind[i] && typeof book.val[i] === 'number' && book.val[i] !== 0) inputs.push(i)
book.recalc('now')
let restless = 0; for (let i = 1; i < book.n; i++) if (book.val[i] !== start[i]) restless++
if (restless) throw new Error(`${restless} results move without any edit, so this would measure something else`)

let lost = 0
const { random } = randomFrom(7), counts = [], sizes = [], plain = []
const shown = (v) => v === MISSING ? null : v === undefined || v === null ? '' : typeof v === 'object' ? { e: v.code } : v
const state = (i, v) => v === MISSING ? 'missing' : book.readSaved.has(i) ? 'copied' : 'calculated'
const states = start.map((v, i) => state(i, v))
/** A change as the plan describes it: who, when, the edit, what it touched, its undo, and every result before and after with its state. */
const change = (id, moved) => JSON.stringify({ artifactId: 'a_7f3k2m9q', branch: 'main', request: 'q_8k2m4x7t', revision: 4127, baseRevision: 4126, changeId: 'c_01jf8x2v7q4n', author: { userId: 'u_4k2j9d', via: 'web' }, session: { id: 's_9x2', number: 88 }, at: '2026-12-18T04:12:55.120Z',
  edits: [{ edit: 'setCells', version: 1, cells: [{ at: `c_${id}`, value: book.val[id] }] }], touched: [{ at: `c_${id}`, aspect: 'content' }],
  undo: { edits: [{ edit: 'setCells', version: 1, cells: [{ at: `c_${id}`, value: shown(start[id]) }] }], results: moved.map((i) => [`c_${i}`, states[i], shown(start[i])]) }, results: moved.map((i) => [`c_${i}`, state(i, book.val[i]), shown(book.val[i])]) })
for (let t = 0; t < 400; t++) {
  const id = inputs[random(inputs.length)]
  book.val[id] = start[id] * 1.1
  book.recalc('now')
  const moved = []
  for (let i = 1; i < book.n; i++) if (book.kind[i] && book.val[i] !== start[i] && !(book.val[i]?.code && book.val[i].code === start[i]?.code)) moved.push(i)
  const text = change(id, moved); lost = Math.max(lost, moved.filter((i) => book.val[i] === MISSING).length)
  counts.push(moved.length); sizes.push(gzipSync(text).length); plain.push(text.length)
  for (let i = 1; i < book.n; i++) book.val[i] = start[i]
}
const at = (list, q) => [...list].sort((a, b) => a - b)[Math.floor((list.length - 1) * q)]
console.log(`${inputs.length} typed numbers, ${book.formulas} formulas. Changed ${counts.length} of the numbers, one at a time. It stood still after ${passes} passes. Most results that one change left without an answer, because they need an add-in: ${lost}`)
for (const [name, list] of [['results that moved', counts], ['the whole change as text, in KB', plain.map((b) => +(b / 1024).toFixed(1))], ['the same, compressed, in KB', sizes.map((b) => +(b / 1024).toFixed(1))]]) console.log(`${name}: half under ${at(list, 0.5)}, 95 of 100 under ${at(list, 0.95)}, most ${Math.max(...list)}, average ${(list.reduce((a, b) => a + b, 0) / list.length).toFixed(1)}`)
