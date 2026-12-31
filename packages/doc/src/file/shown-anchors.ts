import type { Comment } from '@office/draw'
import { everyElement } from '@office/ooxml'
import { betweenMarks, readSpot, textOfBlock, writeSpot } from '../model/address.ts'
import { isDrawn } from '../model/carried-anchors.ts'
import type { DocReader } from '../model/doc.ts'
import { markOf, textOffset } from '../model/ids.ts'
import { nodesAt } from '../model/inline-tree.ts'

type Anchor = Comment['at']
export function shownAnchor(
  doc: DocReader,
  shown: DocReader,
  at: Anchor,
  whole: 'every word' | 'some words',
): Anchor | undefined {
  const spot = readSpot(at),
    before = spot === undefined ? undefined : doc.find(spot.block),
    after = spot === undefined ? undefined : shown.find(spot.block)
  if (spot === undefined || before === undefined || after === undefined || shown.addressOf(at) === undefined)
    return undefined
  const comment = /^c(.+)$/.exec(spot.inside ?? '')?.[1],
    marked = comment === undefined || before.name !== 'w:p' ? undefined : betweenMarks(doc, before, comment)
  if (marked !== undefined && !isDrawn(doc, { paragraph: before, text: textOfBlock(doc, before), ...marked }))
    return undefined
  if (spot.drawing !== undefined || spot.inside !== undefined) return at
  const had = textOfBlock(doc, before),
    has = textOfBlock(shown, after)
  if (spot.words !== undefined && markOf(had) !== spot.words.was) return undefined
  if (had === has || spot.words === undefined)
    return had === has || (whole === 'some words' && has.trim() !== '') ? at : undefined
  const there = new Set(everyElement(after)),
    { from, to } = spot.words,
    nodes = nodesAt(before)
  let start = 0,
    size = 0
  for (const [i, { node, at: here }] of nodes.entries()) {
    const next = nodes[i + 1]?.at ?? had.length,
      isThere = there.has(node)
    if (!isThere && here < to && next > from) return undefined
    if (!isThere) continue
    start += Math.max(0, Math.min(next, from) - here)
    size += Math.max(0, Math.min(next, to) - Math.max(here, from))
  }
  return size === to - from && has.slice(start, start + size) === had.slice(from, to)
    ? writeSpot({
        block: spot.block,
        words: { from: textOffset(start), to: textOffset(start + size), was: markOf(has) },
      })
    : undefined
}
