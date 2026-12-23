import { elementsOf, withChildren, type Element } from '@office/ooxml'
import type { DocStories } from './doc-reader.ts'
import type { BlockId } from './ids.ts'
import { must } from './must-be-there.ts'
import { neighboursAt } from './neighbours.ts'
import { holderOf } from './places.ts'
import type { Neighbours } from './steps.ts'
import { idOf } from './tree.ts'

interface Seat {
  readonly inside: BlockId
  readonly after: BlockId | null
}

export function seatOf(
  doc: DocStories,
  ids: readonly BlockId[],
): {
  readonly run: readonly BlockId[]
  readonly seat: Seat
  readonly near: Neighbours
} {
  const [first] = ids,
    story = must(first === undefined ? undefined : doc.storyOf(first)),
    parent = first === undefined ? story.container : (story.pathTo(first).at(-2) ?? story.container),
    all = elementsOf(parent),
    at = all.findIndex((e) => idOf(e) === first),
    behind = all.slice(0, Math.max(0, at)).findLast((e) => idOf(e) !== undefined)
  let length = 1
  while (length < ids.length && idOf(all[at + length] ?? parent) === ids[length]) length++
  return {
    run: ids.slice(0, length),
    seat: { inside: idOf(parent) ?? story.id, after: behind === undefined ? null : (idOf(behind) ?? null) },
    near: neighboursAt(all, at, at + length),
  }
}
export function checkSeat(doc: DocStories, inside: BlockId, after: BlockId | null): void {
  if (after !== null && after !== inside && holderOf(doc, after) !== inside)
    throw new Error('That is not in this document')
}
export function putBlocks(doc: DocStories, inside: BlockId, after: BlockId | null, blocks: readonly Element[]): void {
  const story = must(doc.storyOf(inside))
  if (after !== null && after !== inside) story.change(after, (e) => [e, ...blocks])
  else
    story.change(inside, (e) => {
      const first = e.children.findIndex(
          (c) =>
            (typeof c !== 'string' && !/Pr$|^w:tblGrid$/.test(c.name)) ||
            (typeof c !== 'string' && c.name === 'w:sectPr'),
        ),
        at = first < 0 ? e.children.length : first
      return [{ ...e, children: [...e.children.slice(0, at), ...blocks, ...e.children.slice(at)] }]
    })
}
export function takeBlocks(doc: DocStories, inside: BlockId, run: readonly BlockId[]): readonly Element[] {
  const going = new Set<BlockId | undefined>(run),
    taken: Element[] = []
  must(doc.storyOf(inside)).change(inside, (e) => [
    withChildren(
      e,
      e.children.filter((c) => {
        const goes = typeof c !== 'string' && going.has(idOf(c))
        if (goes) taken.push(c)
        return !goes
      }),
    ),
  ])
  return taken
}
