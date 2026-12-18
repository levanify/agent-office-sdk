import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { Block } from '../model/flow.ts'
import { headingsOf } from '../model/headings.ts'
import type { BlockId } from '../model/ids.ts'
import { found } from '../model/targets.ts'

export type Reach = { readonly kind: 'blocks'; readonly blocks: readonly Block[]; readonly id: BlockId } | { readonly kind: 'one'; readonly id: BlockId; readonly element: Element }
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
