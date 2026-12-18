import type { Comment } from '@office/draw'
import { readSpot, textOfBlock, writeSpot, type TextPart } from '../model/address.ts'
import { cleanTree } from '../model/clean-tree.ts'
import type { DocReader } from '../model/doc.ts'
import { markOf, textOffset, type BlockId } from '../model/ids.ts'
import { bookmark, withMarks } from '../model/marks.ts'
import { bookmarksOf } from '../model/reference-numbers.ts'
import { acceptAll, settled } from '../model/tracked.ts'

type Anchor = Comment['at']
const name = 'office:shown'
function shownWords(doc: DocReader, shown: DocReader, block: BlockId, { from, to }: TextPart): TextPart | 'hidden' | 'unknown' {
  const p = doc.find(block), now = shown.find(block), path = doc.storyOf(block)?.path
  if (p === undefined || now === undefined || path === undefined) return 'hidden'
  const { start, end } = bookmark(name, name), [marked] = settled(withMarks(p, [{ range: { first: block, last: block, from, to }, start: [start], end: [end] }]), acceptAll), { text } = shown.inline(now)
  const clean = marked === undefined ? now : cleanTree(doc, marked, new Set(shown.part(path)?.relations.map((r) => r.id)), 'screen'), marks = bookmarksOf(clean).filter((m) => m[1] === name).map((m) => m[3]), [first, last] = marks
  if (shown.inline(clean).text !== text || first === undefined || last === undefined) return 'unknown'
  return first < last ? { from: textOffset(first), to: textOffset(last), was: markOf(text) } : 'hidden'
}
export function shownAnchor(doc: DocReader, shown: DocReader, at: Anchor): Anchor | undefined {
  const spot = readSpot(at), before = spot === undefined ? undefined : doc.find(spot.block), after = spot === undefined ? undefined : shown.find(spot.block)
  if (spot === undefined || shown.addressOf(at) === undefined) return undefined
  if (before === undefined || after === undefined || spot.drawing !== undefined || spot.inside !== undefined) return at
  const had = textOfBlock(doc, before), has = textOfBlock(shown, after)
  if (had === has) return at
  if (has.trim() === '') return undefined
  if (spot.words === undefined) return at
  if (markOf(had) !== spot.words.was) return placeOfComment(at)
  const words = shownWords(doc, shown, spot.block, spot.words)
  return words === 'hidden' ? undefined : words === 'unknown' ? placeOfComment(at) : writeSpot({ block: spot.block, words })
}
export function placeOfComment(at: Anchor): Anchor {
  const spot = readSpot(at)
  return spot?.words === undefined ? at : writeSpot({ block: spot.block })
}
