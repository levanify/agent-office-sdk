import { everyElement, type Element } from '@office/ooxml'
import { readSpot } from '../model/address.ts'
import { wholeBlocks } from '../model/block-steps.ts'
import type { DocReader } from '../model/doc.ts'
import type { BlockId } from '../model/ids.ts'
import { linkPlace } from '../model/places.ts'
import type { Step } from '../model/steps.ts'
import { idsIn } from '../model/story.ts'
import { putting, type Seat } from '../model/targets.ts'
import { idOf } from '../model/tree.ts'
import { isOwnControl } from './carried.ts'
import type { Comparison } from './comparison.ts'
import type { Ask } from './findings.ts'
import type { Matching } from './matched-blocks.ts'

export const mineIds = ({ mineOf, joined }: Comparison, all: readonly Element[]): readonly BlockId[] => all.flatMap((e) => { const id = idOf(e), own = id === undefined ? undefined : mineOf.get(id); return own === undefined ? [] : joined.get(own) ?? [own] })
export const foundIn = (now: DocReader, ids: readonly BlockId[]): readonly Element[] => ids.flatMap((id) => now.find(id) ?? [])
export function tellTwins(cmp: Comparison, { twins, gone }: Matching, changed: ReadonlySet<Element>): void {
  const left = new Set(gone.flat())
  for (const group of twins) if (group.some((u) => left.has(u) || u.blocks.some((b) => changed.has(b)))) for (const own of mineIds(cmp, group.flatMap((u) => u.blocks))) cmp.twin(own)
}
export function movedTo(cmp: Comparison, now: DocReader, ids: readonly BlockId[], came: readonly Element[], seat: Seat): readonly Step[] {
  const found = ids.flatMap((id) => { const e = now.find(id); return e === undefined ? [] : [{ id, element: e, spot: { block: id } }] }), whole = wholeBlocks(now, found), held = came.some((c) => { const id = idOf(c); return id !== undefined && (cmp.came.storyOf(id)?.pathTo(id) ?? []).some((e) => e.name === 'w:sdt' && !isOwnControl(e)) })
  if (held || (whole.length === found.length && found.every((f) => whole.includes(f.id)))) return [{ kind: 'move', ids: [...whole], ...seat }]
  return [{ kind: 'take', ids: [...whole] }, putting(seat, found.map((f) => f.element))]
}
export const notThere = 'A change that was made in Office could not be put into this version'
export function asksFor(cmp: Comparison, now: DocReader, gone: readonly Element[]): readonly Ask[] {
  const ids = new Set(gone.flatMap(idsIn)), { links, sources, comments } = now.margin, at = (anchor: string): BlockId | undefined => { const block = readSpot(anchor)?.block; return block !== undefined && ids.has(block) ? block : undefined }, tags = new Set(gone.flatMap((e) => [...everyElement(e)].flatMap((x) => (x.name === 'w:tag' ? [x.attributes['w:val'] ?? ''] : []))))
  return [
    ...links.flatMap((l): readonly Ask[] => { const block = at(l.at); return block === undefined || !tags.has(`office:${l.id}`) ? [] : [{ place: linkPlace(cmp.mine, block, l.id), why: 'This held a number that is linked to another file. It was deleted in Office, and the link with it' }] }),
    ...sources.flatMap((s): readonly Ask[] => { const block = at(s.at); return block === undefined ? [] : [{ place: cmp.mine.placeOf(block), why: 'This had a source. It was deleted in Office' }] }),
    ...comments.flatMap((c): readonly Ask[] => { const block = c.open ? at(c.at) : undefined; return block === undefined ? [] : [{ place: cmp.mine.placeOf(block), why: 'There is an open comment here. The text was deleted in Office' }] }),
  ]
}
