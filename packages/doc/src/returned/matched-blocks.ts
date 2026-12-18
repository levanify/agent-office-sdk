import { longestRun, pairLines, type LineToMatch } from '@office/core'
import { child, type Element } from '@office/ooxml'
import { idOf } from '../model/tree.ts'
import type { DocReader } from '../model/doc.ts'
import { fieldsIn } from '../model/fields.ts'
import { flowing, paragraphsIn } from '../model/flow.ts'
import { codeSaid, countedAgain } from './beads.ts'
import { thingSaid } from './object-names.ts'

export interface Unit { readonly blocks: readonly Element[]; readonly field: string | undefined; readonly line: LineToMatch }
export interface Met { readonly gave: readonly Unit[]; readonly came: readonly Unit[]; readonly sure: boolean }
export interface Arrival { readonly behind: Unit | undefined; readonly made: readonly Unit[]; readonly moved: Met | undefined }
export interface Matching { readonly met: readonly Met[]; readonly gone: readonly (readonly Unit[])[]; readonly arrivals: readonly Arrival[]; readonly twins: readonly (readonly Unit[])[] }

export const wordsOf = (text: string): readonly string[] => text.match(/[\p{L}\p{N}]+/gu) ?? []
export function textSaid(doc: DocReader, path: string, p: Element): string {
  return doc.inline(p).pieces.map((x) => (x.field !== undefined && countedAgain.has(codeSaid(x.field.code).split(' ')[0] ?? '') ? '' : x.kind === 'object' ? ` ${thingSaid(doc, path, x.node).key} ` : x.kind === 'note' ? '' : x.text)).join('')
}
const styleName = (doc: DocReader, p: Element): string => doc.formatting.sheet.style(doc.formatting.styleOf(p))?.name.toLowerCase() ?? ''
export function lineOf(doc: DocReader, path: string, e: Element): LineToMatch {
  if (e.name !== 'w:p') { const words = [...paragraphsIn([e])].flatMap((p) => wordsOf(textSaid(doc, path, p))), text = [...paragraphsIn([e])].map((p) => textSaid(doc, path, p)).join('\n'); return { print: `table ${text}`, words: words.length === 0 ? ['|'] : words.map((w) => `|${w}`) } }
  const text = textSaid(doc, path, e), id = e.attributes['w14:paraId'], section = child(child(e, 'w:pPr'), 'w:sectPr') === undefined ? '' : ' section'
  return { ...(id === undefined ? {} : { id }), print: `${text}${text === '' ? '' : ` ${styleName(doc, e)}`}${section}`, words: wordsOf(text) }
}
export function unitsOf(doc: DocReader, path: string, holder: readonly Element[]): readonly Unit[] {
  const blocks = [...flowing(holder)], fieldOf = new Map<string, string>()
  for (const f of fieldsIn([...paragraphsIn(holder)])) if (f.ended && f.paragraphs.length > 1 && countedAgain.has(f.name)) for (const id of f.paragraphs) fieldOf.set(id, `${codeSaid(f.code)} ${f.paragraphs[0] ?? ''}`)
  const out: Unit[] = []
  let last: string | undefined
  for (const e of blocks) {
    const field = fieldOf.get(idOf(e) ?? ''), before = out.at(-1), line = lineOf(doc, path, e)
    if (field !== undefined && field === last && before !== undefined) out.splice(-1, 1, { ...before, blocks: [...before.blocks, e] })
    else out.push(field === undefined ? { blocks: [e], field, line } : { blocks: [e], field: field.slice(0, field.lastIndexOf(' ')), line: { print: `field ${field.slice(0, field.indexOf(' '))}`, words: [`field ${field.slice(0, field.indexOf(' '))}`] } })
    last = field
  }
  return out
}
const kindOf = (u: Unit | undefined): string => (u?.field !== undefined ? 'field' : u?.blocks[0]?.name ?? '')
const isText = (u: Unit | undefined): boolean => kindOf(u) === 'w:p'

class SpareWords {
  #left = new Map<string, number>()
  constructor(words: readonly string[], without: readonly string[]) {
    for (const w of words) this.#left.set(w, (this.#left.get(w) ?? 0) + 1)
    for (const w of without) { const n = this.#left.get(w) ?? 0; if (n > 0) this.#left.set(w, n - 1) }
  }
  covers(words: readonly string[]): boolean {
    const trial = new Map(this.#left)
    let found = 0
    for (const w of words) { const n = trial.get(w) ?? 0; if (n > 0) { trial.set(w, n - 1); found++ } }
    if (words.length === 0 || found / words.length < 0.6) return false
    this.#left = trial
    return true
  }
}
function neighbours(all: readonly Unit[], at: number, spare: SpareWords, isFree: (i: number) => boolean): readonly number[] {
  const out = [at]
  for (const way of [1, -1]) for (let i = at + way; ; i += way) { const u = all[i]; if (u === undefined || !isText(u) || !isFree(i) || !spare.covers(u.line.words)) break; if (way > 0) out.push(i); else out.unshift(i) }
  return out
}

function timesSaid(all: readonly Unit[]): ReadonlyMap<string, number> {
  const out = new Map<string, number>()
  for (const { line } of all) out.set(line.print, (out.get(line.print) ?? 0) + 1)
  return out
}
export function matched(gave: readonly Unit[], came: readonly Unit[]): Matching {
  const { oldOf, unsure, twins } = pairLines(gave.map((u) => u.line), came.map((u) => u.line)), guessed = new Set(unsure), before = timesSaid(gave), after = timesSaid(came), pairs = new Map<number, number>(), metOf = new Map<number, Met>(), usedOld = new Set<number>(), usedNow = new Set<number>()
  for (const [j, i] of oldOf.entries()) if (i !== undefined && kindOf(gave[i]) === kindOf(came[j])) { pairs.set(j, i); usedOld.add(i); usedNow.add(j) }
  const pick = (all: readonly Unit[], these: readonly number[]): readonly Unit[] => these.flatMap((n) => all[n] ?? []), met: Met[] = [], lastOld = new Map<Met, number>()
  for (const [j, i] of pairs) {
    const g = gave[i], c = came[j]
    if (g === undefined || c === undefined) continue
    let olds: readonly number[] = [i], nows: readonly number[] = [j]
    if (isText(g) && isText(c) && g.line.print !== c.line.print) {
      nows = neighbours(came, j, new SpareWords(g.line.words, c.line.words), (n) => !usedNow.has(n))
      if (nows.length === 1) olds = neighbours(gave, i, new SpareWords(c.line.words, g.line.words), (n) => !usedOld.has(n))
    }
    for (const n of olds) usedOld.add(n)
    for (const n of nows) usedNow.add(n)
    const one: Met = { gave: pick(gave, olds), came: pick(came, nows), sure: g.line.print === c.line.print ? (after.get(c.line.print) ?? 0) <= (before.get(g.line.print) ?? 0) || g.line.words.length === 0 || (g.line.id !== undefined && g.line.id === c.line.id) : !guessed.has(j) || (gave.length === 1 && came.length === 1) }
    met.push(one)
    lastOld.set(one, olds.at(-1) ?? i)
    for (const n of nows) metOf.set(n, one)
  }
  return { met, gone: groups(gave, (i) => !usedOld.has(i)), arrivals: arrivalsIn(came, gave, metOf, lastOld), twins: twins.map((t) => pick(gave, t.old)) }
}
function groups(all: readonly Unit[], takes: (i: number) => boolean): readonly (readonly Unit[])[] {
  const out: Unit[][] = []
  for (const [i, u] of all.entries()) if (takes(i)) { if (i > 0 && takes(i - 1)) out.at(-1)?.push(u); else out.push([u]) }
  return out
}
function arrivalsIn(came: readonly Unit[], gave: readonly Unit[], metOf: ReadonlyMap<number, Met>, lastOld: ReadonlyMap<Met, number>): readonly Arrival[] {
  const order = [...new Set([...metOf].sort(([a], [b]) => a - b).map(([, m]) => m))].map((m) => ({ m, i: lastOld.get(m) ?? 0 })), stays = new Set<Met>([...longestRun(order.map((o) => o.i))].flatMap((n) => order[n]?.m ?? []))
  const out: Arrival[] = []
  let behind: Unit | undefined, made: Unit[] = []
  const flush = (): void => { if (made.length > 0) out.push({ behind, made, moved: undefined }); made = [] }
  for (const [j, u] of came.entries()) {
    const m = metOf.get(j)
    if (m === undefined) { made.push(u); continue }
    if (metOf.get(j - 1) === m) continue
    flush()
    if (stays.has(m)) behind = gave[lastOld.get(m) ?? -1]
    else out.push({ behind, made: [], moved: m })
  }
  flush()
  return out
}
