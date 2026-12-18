import { element, elementsOf, everyElement, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { paragraphsIn } from './flow.ts'
import type { BlockId } from './ids.ts'
import { readSpot } from './address.ts'
import { insertAt } from './inline-tree.ts'
import { idOf } from './tree.ts'
import { markOf } from './ids.ts'
import { readInline } from './inline.ts'

export interface Range { readonly first: BlockId; readonly last: BlockId; readonly from: number; readonly to: number | undefined }
export function rangeOf(doc: DocReader, anchor: string): Range | undefined {
  const spot = readSpot(anchor), e = spot === undefined ? undefined : doc.find(spot.block)
  if (spot === undefined || e === undefined) return undefined
  const inside = e.name === 'w:p' ? [e] : [...paragraphsIn(e.name === 'w:tbl' ? [e] : e.name === 'w:tr' ? [{ name: 'w:tbl', attributes: {}, children: [e] }] : elementsOf(e))], first = inside[0], last = inside.at(-1)
  const firstId = first === undefined ? undefined : idOf(first), lastId = last === undefined ? undefined : idOf(last)
  if (first === undefined || firstId === undefined || lastId === undefined) return undefined
  const { words } = spot, fits = words !== undefined && markOf(readInline(first).text) === words.was
  return { first: firstId, last: lastId, from: fits ? words.from : 0, to: fits ? words.to : undefined }
}
export type Mark = { readonly range: Range; readonly start: readonly Element[]; readonly end: readonly Element[] }
export function withMarks(paragraph: Element, marks: readonly Mark[]): Element {
  const id = idOf(paragraph)
  let next = paragraph
  for (const { range, start, end } of marks) {
    if (range.last === id) next = range.to === undefined ? withChildren(next, [...next.children, ...end]) : insertAt(next, range.to, end)
    if (range.first === id) next = range.from === 0 ? atStart(next, start) : insertAt(next, range.from, start)
  }
  return next
}
const atStart = (p: Element, nodes: readonly Element[]): Element => {
  const first = p.children.findIndex((c) => typeof c !== 'string' && c.name !== 'w:pPr'), at = first < 0 ? p.children.length : first
  return withChildren(p, [...p.children.slice(0, at), ...nodes, ...p.children.slice(at)])
}
export const bookmark = (id: string, name: string): { readonly start: Element; readonly end: Element } => ({ start: element('w:bookmarkStart', { 'w:id': id, 'w:name': name }), end: element('w:bookmarkEnd', { 'w:id': id }) })
export function blockHolding(doc: DocReader, matches: (e: Element) => boolean): BlockId | undefined {
  for (const story of doc.stories) for (const b of story.blocks) {
    if (matches(b)) return idOf(b)
    for (const p of paragraphsIn(b.name === 'w:footnote' || b.name === 'w:endnote' ? elementsOf(b) : [b])) for (const e of everyElement(p)) if (matches(e)) return idOf(p)
  }
  return undefined
}
