import { isRefusal, refuse, type Refusal } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import { readSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn, type Block } from '../model/flow.ts'
import { headingsOf } from '../model/headings.ts'
import type { BlockId } from '../model/ids.ts'
import { found } from '../model/targets.ts'
import { idOf } from '../model/tree.ts'

export type Reach = { readonly kind: 'blocks'; readonly blocks: readonly Block[]; readonly id: BlockId } | { readonly kind: 'one'; readonly id: BlockId; readonly element: Element }
export const partOf = (doc: DocReader, place: string | undefined): string | undefined => (place !== undefined && /^\s*document\s*$/i.test(place) && isRefusal(found(doc, place)) ? undefined : place)
export function nearTo(doc: DocReader, asked: string | undefined): ((anchor: string) => boolean) | Refusal<'invalid'> {
  const place = partOf(doc, asked), at = place === undefined ? undefined : reachOf(doc, place)
  if (isRefusal(at)) return at
  if (at === undefined) return () => true
  const tops = at.kind === 'blocks' ? at.blocks.map((b) => b.element) : [at.element], inside = new Set<string | undefined>([at.id, ...doc.placeOf(at.id).split('/'), ...tops.flatMap((e) => [idOf(e), ...[...paragraphsIn(e.name === 'w:p' || e.name === 'w:tbl' ? [e] : elementsOf(e))].map(idOf)])])
  return (anchor) => inside.has(readSpot(anchor)?.block)
}
export function reachOf(doc: DocReader, address: string): Reach | Refusal<'invalid'> {
  if (/^change\s/i.test(address.trim())) return refuse('invalid', 'The outline lists every tracked change with its words')
  const at = found(doc, address)
  if (isRefusal(at)) return at
  const { id, element } = at, section = /^section\s/i.test(address.trim()) ? doc.sections.find((s) => s.id === id) : undefined
  if (section !== undefined) return { kind: 'blocks', id, blocks: doc.blocks.slice(section.from, section.to) }
  const first = doc.blockAt(id), all = headingsOf(doc), own = all.findIndex((h) => h.block === id), heading = all[own]
  if (heading === undefined || first === undefined || at.spot.words !== undefined || /^paragraph\s+\d+$/i.test(address.trim())) return { kind: 'one', id, element }
  const next = all.slice(own + 1).find((h) => h.level <= heading.level), end = next === undefined ? undefined : doc.blockAt(next.block)
  return { kind: 'blocks', id, blocks: doc.blocks.slice(first, end) }
}
