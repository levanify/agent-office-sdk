import { child, childrenOf, everyElement, withAttributes, withChildren, type Element, type Node } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { Style } from '../model/style-sheet.ts'
import { idOf, valueOf } from '../model/tree.ts'
import { paragraphsIn } from '../model/flow.ts'

export interface Vocabulary {
  readonly styles: ReadonlyMap<string, string>
  readonly lists: ReadonlyMap<string, string>
  readonly counts: ReadonlyMap<string, string>
  readonly givenLists: ReadonlyMap<string, string>
  readonly newStyles: readonly Style[]
  readonly newLists: readonly string[]
}
export type ParagraphPairs = readonly (readonly [Element, Element])[]
const treeOf = (doc: DocReader, kind: 'numbering'): Element | undefined => { const path = doc.related(kind); return path === undefined ? undefined : doc.tree(path) }
const numbersOf = (doc: DocReader, name: 'w:num' | 'w:abstractNum', id: 'w:numId' | 'w:abstractNumId'): readonly string[] => childrenOf(treeOf(doc, 'numbering'), name).map((e) => e.attributes[id] ?? '')
export const numOf = (doc: DocReader, list: string): Element | undefined => childrenOf(treeOf(doc, 'numbering'), 'w:num').find((e) => e.attributes['w:numId'] === list)
export const countingOf = (doc: DocReader, list: string): string | undefined => valueOf(numOf(doc, list), 'w:abstractNumId')
export const abstractOf = (doc: DocReader, id: string): Element | undefined => childrenOf(treeOf(doc, 'numbering'), 'w:abstractNum').find((e) => e.attributes['w:abstractNumId'] === id)

const naming: ReadonlySet<string> = new Set(['w:pStyle', 'w:rStyle', 'w:tblStyle'])
function usedIn(doc: DocReader): { readonly styles: ReadonlySet<string>; readonly lists: ReadonlySet<string> } {
  const styles = new Set<string>(), lists = new Set<string>()
  for (const story of doc.stories) for (const b of story.blocks) for (const e of everyElement(b)) { const value = e.attributes['w:val']; if (value !== undefined) { if (naming.has(e.name)) styles.add(value); else if (e.name === 'w:numId' && value !== '0') lists.add(value) } }
  return { styles, lists }
}
function styleNames(mine: DocReader, came: DocReader, used: ReadonlySet<string>, fresh: () => string): Pick<Vocabulary, 'styles' | 'newStyles'> {
  const own = mine.formatting.sheet, theirs = came.formatting.sheet, styles = new Map<string, string>(), newStyles: Style[] = [], taken = new Set(own.all.map((s) => s.id))
  const key = (s: Style): string => `${s.kind}:${s.name.trim().toLowerCase().replaceAll(/\s+/g, ' ')}`, waiting = Map.groupBy(own.all, key), names = Map.groupBy(theirs.all, key)
  for (const [name, all] of names) {
    const there = [...(waiting.get(name) ?? [])], later: Style[] = []
    for (const s of all) { const at = there.findIndex((x) => x.id === s.id); if (at < 0) later.push(s); else { styles.set(s.id, s.id); there.splice(at, 1) } }
    for (const s of later) { const next = there.shift() ?? (s.standard ? own.standard(s.kind) : own.named(s.name, s.kind)); if (next !== undefined) styles.set(s.id, next.id) }
  }
  const wanted = [...used]
  for (let i = 0; i < wanted.length; i++) {
    const s = theirs.style(wanted[i])
    if (s === undefined || styles.has(s.id)) continue
    const id = taken.has(s.id) ? `s${fresh()}` : s.id
    taken.add(id)
    styles.set(s.id, id)
    newStyles.push(s)
    for (const name of ['w:basedOn', 'w:link', 'w:next']) { const other = valueOf(s.element, name); if (other !== undefined) wanted.push(other) }
  }
  return { styles, newStyles }
}
const listIn = (p: Element): string | undefined => { const id = valueOf(child(child(p, 'w:pPr'), 'w:numPr'), 'w:numId'); return id === '0' ? undefined : id }
function listVotes(pairs: ParagraphPairs, gave: DocReader, came: DocReader): ReadonlyMap<string, ReadonlyMap<string, number>> {
  const votes = new Map<string, Map<string, number>>(), vote = (theirs: string | undefined, ours: string | undefined): void => { if (theirs === undefined || ours === undefined) return; const its = votes.get(theirs) ?? new Map<string, number>(); votes.set(theirs, its.set(ours, (its.get(ours) ?? 0) + 1)) }
  for (const [g, c] of pairs) vote(listIn(c), listIn(g))
  for (const s of came.formatting.sheet.all) vote(listIn(s.element), (() => { const own = gave.formatting.sheet.named(s.name, s.kind); return own === undefined ? undefined : listIn(own.element) })())
  return votes
}
export function vocabularyOf({ mine, gave, came }: { readonly mine: DocReader; readonly gave: DocReader; readonly came: DocReader }, pairs: ParagraphPairs, fresh: () => string): Vocabulary {
  const used = usedIn(came), { styles, newStyles } = styleNames(mine, came, used.styles, fresh), votes = listVotes(pairs, gave, came), toGave = new Map<string, string>(), taken = new Set<string>()
  const gaveLevels = saidLevels(gave), cameLevels = saidLevels(came), stillThere = new Set(cameLevels.values()), isSame = (theirs: string, ours: string): boolean => cameLevels.get(theirs) === gaveLevels.get(ours)
  const ranked = [...votes].flatMap(([theirs, its]) => [...its].filter(([ours]) => isSame(theirs, ours) || !stillThere.has(gaveLevels.get(ours) ?? '')).map(([ours, count]) => ({ theirs, ours, count: count + (theirs === ours ? 1_000_000 : 0) }))).sort((a, b) => b.count - a.count)
  for (const { theirs, ours } of ranked) if (!toGave.has(theirs) && !taken.has(ours)) { toGave.set(theirs, ours); taken.add(ours) }
  for (const list of used.lists) if (!toGave.has(list) && !taken.has(list) && gave.formatting.numbering.has(list) && isSame(list, list)) { toGave.set(list, list); taken.add(list) }
  const given = numbersOf(gave, 'w:num', 'w:numId'), own = numbersOf(mine, 'w:num', 'w:numId'), givenLists = new Map(given.length === own.length ? given.map((id, i) => [id, own[i] ?? id] as const) : given.map((id) => [id, id] as const))
  const lists = new Map([...toGave].map(([theirs, ours]) => [theirs, givenLists.get(ours) ?? ours] as const)), counts = new Map<string, string>(), newLists: string[] = []
  for (const [theirs, ours] of lists) { const a = countingOf(came, theirs), b = countingOf(mine, ours); if (a !== undefined && b !== undefined && !counts.has(a)) counts.set(a, b) }
  for (const list of new Set([...used.lists, ...newStyles.flatMap((s) => listIn(s.element) ?? [])])) if (!lists.has(list) && came.formatting.numbering.has(list)) { lists.set(list, `x${fresh()}`); newLists.push(list) }
  return { styles, lists, counts, givenLists, newStyles, newLists }
}
export const levelsSaid = (doc: DocReader, list: string): readonly string[] => (doc.formatting.numbering.list(list)?.levels ?? []).map((l) => (l === undefined ? '' : JSON.stringify([l.start, l.format, l.text, l.after, l.align, l.paragraph.left ?? 0, l.paragraph.first ?? 0, l.run.bold ?? false, l.run.colour ?? null, l.run.size ?? null])))
const saidLevels = (doc: DocReader): ReadonlyMap<string, string> => new Map(numbersOf(doc, 'w:num', 'w:numId').map((list) => [list, JSON.stringify(levelsSaid(doc, list))]))

export function styleInWords(words: Vocabulary, e: Element): Element {
  const inner = (x: Element): Element | undefined => {
    const value = x.attributes['w:val']
    if (x.name === 'w:rsid') return undefined
    if (/^w:(basedOn|next|link|pStyle|rStyle|tblStyle)$/.test(x.name)) { const to = words.styles.get(value ?? ''); return to === undefined ? undefined : withAttributes(x, { 'w:val': to }) }
    if (x.name === 'w:numId') return value === '0' ? x : words.lists.get(value ?? '') === undefined ? undefined : withAttributes(x, { 'w:val': words.lists.get(value ?? '') })
    return withChildren(x, x.children.flatMap((c): readonly Node[] => { const next = typeof c === 'string' ? c : inner(c); return next === undefined ? [] : [next] }))
  }
  return inner(e) ?? e
}
export const blocksOfPairs = (pairs: readonly (readonly [readonly Element[], readonly Element[]])[]): ParagraphPairs => pairs.flatMap(([g, c]) => { const a = [...paragraphsIn(g)], b = [...paragraphsIn(c)]; return a.length === b.length ? a.flatMap((p, i) => { const other = b[i]; return other === undefined || idOf(p) === undefined ? [] : [[p, other] as const] }) : [] })
