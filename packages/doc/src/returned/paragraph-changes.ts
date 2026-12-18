import { child, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { idOf } from '../model/tree.ts'
import { beadsOf, wordsAmong, type Bead } from './beads.ts'
import { nameByPerson } from './carried.ts'
import { lookChanges, markChanges, settingChanges, type Comparison, type Where } from './comparison.ts'
import { keptIn } from './kept-words.ts'
import { isThing, thingSaid } from './object-names.ts'
import type { PropertyChange } from './properties.ts'

export interface Placed { readonly bead: Bead; readonly paragraph: number }
export type Strung = readonly Placed[]
export const nameIn = (doc: DocReader, path: string) => (node: Element): string => thingSaid(doc, path, node).key
export const strung = (doc: DocReader, path: string, paragraphs: readonly Element[]): Strung => paragraphs.flatMap((p, paragraph) => beadsOf(p, nameIn(doc, path)).map((bead) => ({ bead, paragraph })))
export const contentIn = (all: Strung): Strung => all.filter((x) => x.bead.kind !== 'mark')

const tracks: ReadonlyMap<string, string> = new Map([['w:ins', 'ins'], ['w:moveTo', 'ins'], ['w:del', 'del'], ['w:moveFrom', 'del']])
export const isTrack = (e: Element): boolean => tracks.has(e.name)
export const trackOf = ({ around }: Bead): string => around.filter(isTrack).map((e) => `${tracks.get(e.name) ?? ''}|${e.attributes['w:author'] ?? ''}|${(e.attributes['w:date'] ?? '').slice(0, 16)}`).join(' ')
export function leadsTo(doc: DocReader, path: string, { around }: Bead): string {
  const link = around.find((e) => e.name === 'w:hyperlink'), outside = link === undefined ? undefined : doc.relation(path, link.attributes['r:id'])?.target
  return link === undefined ? '' : `${outside ?? ''}#${link.attributes['w:anchor'] ?? ''}`
}
export interface KeptBead { readonly kind: 'kept'; readonly gave: number; readonly came: Placed; readonly look: readonly PropertyChange[]; readonly track: boolean; readonly link: boolean; readonly thing: boolean }
export type Move = KeptBead | { readonly kind: 'gone'; readonly gave: number } | { readonly kind: 'made'; readonly came: Placed }
export interface ParagraphChange { readonly moves: readonly Move[]; readonly settings: readonly PropertyChange[]; readonly mark: readonly PropertyChange[] }

function keptBeads(old: Strung, now: Strung): ReadonlyMap<number, number> {
  const a = wordsAmong(old.map((x) => x.bead)), b = wordsAmong(now.map((x) => x.bead)), out = new Map<number, number>()
  for (const [i, j] of keptIn(a.map((w) => w.key), b.map((w) => w.key))) { const from = a[i], to = b[j]; if (from !== undefined && to !== undefined) for (let n = 0; n < from.to - from.from; n++) out.set(to.from + n, from.from + n) }
  return out
}
function withSwaps(kept: ReadonlyMap<number, number>, old: Strung, now: Strung): ReadonlyMap<number, number> {
  const out = new Map(kept), used = new Set(kept.values()), olds = new Map<number, readonly number[]>(), nows = new Map<number, readonly number[]>()
  let behind = -1
  const nowOf = new Map([...kept].map(([j, i]) => [i, j]))
  for (const [i, x] of old.entries()) { const j = nowOf.get(i); if (j !== undefined) behind = j; else if (!used.has(i) && isThing(x.bead.key)) olds.set(behind, [...(olds.get(behind) ?? []), i]) }
  behind = -1
  for (const [j, x] of now.entries()) if (kept.has(j)) behind = j; else if (isThing(x.bead.key)) nows.set(behind, [...(nows.get(behind) ?? []), j])
  for (const [at, [i, ...others]] of olds) { const [j, ...more] = nows.get(at) ?? []; if (i !== undefined && j !== undefined && others.length + more.length === 0) out.set(j, i) }
  return out
}
export const oldOfNow = (old: Strung, now: Strung): ReadonlyMap<number, number> => withSwaps(keptBeads(old, now), old, now)
const bookmarks = (all: Strung): ReadonlySet<string> => new Set(all.flatMap((x) => x.bead.items.flatMap(({ node }) => nameByPerson(node) ?? [])))
export function newMarks(cmp: Comparison, beads: Strung): ReadonlySet<Bead> {
  const names = new Set([...bookmarks(beads)].filter((n) => !cmp.named.has(n))), numbers = new Set<string>(), out = new Set<Bead>()
  if (names.size === 0) return out
  for (const { bead } of beads) for (const { node } of bead.items) {
    const number = node.attributes['w:id'] ?? ''
    if (node.name === 'w:bookmarkStart' && names.has(node.attributes['w:name'] ?? '')) { numbers.add(number); out.add(bead) }
    if (node.name === 'w:bookmarkEnd' && numbers.delete(number)) out.add(bead)
  }
  return numbers.size > 0 ? new Set() : out
}
export function paragraphChange(cmp: Comparison, where: Where, gs: readonly Element[], cs: readonly Element[]): ParagraphChange | undefined {
  const [g] = gs, [c] = cs, single = gs.length === 1 && cs.length === 1 && g !== undefined && c !== undefined
  const everything = strung(cmp.came, where.came, cs), old = contentIn(strung(cmp.gave, where.gave, gs)), marks = newMarks(cmp, everything), now = everything.filter((x) => x.bead.kind !== 'mark' || marks.has(x.bead)), kept = withSwaps(keptBeads(old, now), old, now)
  const moves: Move[] = [], known = new Map<Element, { readonly run: Element; readonly changes: readonly PropertyChange[] }>()
  let at = 0, changed = !single
  const look = (from: Placed, to: Placed): readonly PropertyChange[] => {
    const before = from.bead.items[0]?.run, after = to.bead.items[0]?.run, gp = gs[from.paragraph], cp = cs[to.paragraph]
    if (gp === undefined || cp === undefined || before === undefined || after === undefined) return []
    const seen = known.get(after)
    if (seen?.run === before) return seen.changes
    const changes = lookChanges(cmp, where, { run: before, paragraph: gp }, { run: after, paragraph: cp })
    known.set(after, { run: before, changes })
    return changes
  }
  const goneUntil = (end: number): void => { for (; at < end; at++) { moves.push({ kind: 'gone', gave: at }); changed = true } }
  for (const [j, came] of now.entries()) {
    const i = kept.get(j), from = i === undefined ? undefined : old[i]
    if (i === undefined || from === undefined) { moves.push({ kind: 'made', came }); changed = true; continue }
    goneUntil(i)
    at = i + 1
    if (from.bead.key.endsWith('noteReference')) { const a = from.bead.items[0], b = came.bead.items[0]; if (a !== undefined && b !== undefined) cmp.met(a.node, b.node) }
    const changes = look(from, came), track = trackOf(from.bead) !== trackOf(came.bead), link = leadsTo(cmp.gave, where.gave, from.bead) !== leadsTo(cmp.came, where.came, came.bead), [was] = from.bead.items, [is] = came.bead.items
    const thing = isThing(came.bead.key) && was !== undefined && is !== undefined && (from.bead.key !== came.bead.key || thingSaid(cmp.gave, where.gave, was.node).detail !== thingSaid(cmp.came, where.came, is.node).detail)
    if (changes.length > 0 || track || link || thing) changed = true
    moves.push({ kind: 'kept', gave: i, came, look: changes, track, link, thing })
  }
  goneUntil(old.length)
  if (g === undefined || c === undefined) return undefined
  const settings = settingChanges(cmp, where, g, c), mark = markChanges(cmp, where, g, c)
  return changed || settings.length + mark.length > 0 ? { moves, settings, mark } : undefined
}
export const idsOf = (all: readonly Element[]) => all.flatMap((e) => idOf(e) ?? [])
export const sectionIn = (p: Element): Element | undefined => child(child(p, 'w:pPr'), 'w:sectPr')
