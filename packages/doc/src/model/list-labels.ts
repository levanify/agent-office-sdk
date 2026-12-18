import { elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { Formatting } from './formatting.ts'
import type { BlockId } from './ids.ts'
import { ListCounter, type ListLabel } from './numbering.ts'
import type { ListPlace } from './paragraph-format.ts'
import { idOf } from './tree.ts'

export interface Listed { readonly id: BlockId | undefined; readonly place: ListPlace }
export interface CountedLists { readonly version: number; readonly formatting: Formatting; readonly labels: ReadonlyMap<BlockId, ListLabel>; readonly inBlock: WeakMap<Element, readonly Listed[]>; readonly order: readonly (readonly Listed[])[] }
const none: readonly Listed[] = []
const sameLabel = (a: ListLabel | undefined, b: ListLabel): boolean => a !== undefined && a.text === b.text && a.level === b.level && a.depth === b.depth && a.list === b.list && a.number === b.number

export function countedLists(doc: DocReader, before: CountedLists | undefined): CountedLists {
  const { formatting, version } = doc, known = before?.formatting === formatting ? before : undefined, inBlock = known?.inBlock ?? new WeakMap<Element, readonly Listed[]>()
  const inside = (block: Element): readonly Listed[] => {
    const found = inBlock.get(block)
    if (found !== undefined) return found
    const list = (block.name === 'w:footnote' || block.name === 'w:endnote' ? elementsOf(block) : [block]).flatMap(doc.paragraphsOf).flatMap((p): readonly Listed[] => { const { list: place } = formatting.paragraph(p); return place === undefined ? [] : [{ id: idOf(p), place }] }), made = list.length === 0 ? none : list
    inBlock.set(block, made)
    return made
  }
  const order: (readonly Listed[])[] = []
  for (const story of doc.stories) { for (const b of story.blocks) { const list = inside(b); if (list !== none) order.push(list) } order.push(none) }
  if (known !== undefined && order.length === known.order.length && order.every((list, i) => list === known.order[i])) return { ...known, version }
  const labels = new Map<BlockId, ListLabel>()
  let counter = new ListCounter(formatting.numbering)
  for (const list of order) {
    if (list === none) { counter = new ListCounter(formatting.numbering); continue }
    for (const { id, place } of list) {
      const label = counter.next(place), old = id === undefined ? undefined : known?.labels.get(id)
      if (label !== undefined && id !== undefined) labels.set(id, old !== undefined && sameLabel(old, label) ? old : label)
    }
  }
  return { version, formatting, labels, inBlock, order }
}
