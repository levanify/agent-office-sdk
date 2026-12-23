import { isRefusal, refuse } from '@office/core'
import type { Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { fieldSeats } from './field-results.ts'
import type { Reach } from './bookmarks.ts'
import type { BlockId } from './ids.ts'
import { fieldName, fieldWords } from './inline.ts'
import { found, type FoundBlock, type Invalid } from './targets.ts'

export interface Caption {
  readonly id: BlockId
  readonly paragraph: Element
  readonly label: Reach
}
export function captionIn(doc: DocReader, id: BlockId, p: Element): Caption | undefined {
  if (!doc.holds(p).fields) return undefined
  const seat = fieldSeats(p).find((f) => fieldName(f.code) === 'SEQ'),
    piece =
      seat === undefined
        ? undefined
        : doc.inline(p).pieces.findLast((x) => x.field !== undefined && fieldName(x.field.code) === 'SEQ')
  return piece === undefined ? undefined : { id, paragraph: p, label: { from: 0, to: piece.to } }
}
const canHaveCaption = (doc: DocReader, at: FoundBlock) =>
  at.element.name === 'w:tbl' ||
  (at.element.name === 'w:p' && doc.inline(at.element).pieces.some((x) => x.kind === 'object'))
export function captionOf(doc: DocReader, at: FoundBlock): Caption | undefined {
  const own = at.element.name === 'w:p' ? captionIn(doc, at.id, at.element) : undefined,
    n = doc.blockAt(at.id)
  if (own !== undefined || n === undefined || !canHaveCaption(doc, at)) return own
  for (const beside of at.element.name === 'w:tbl' ? [n - 1, n + 1] : [n + 1, n - 1]) {
    const b = doc.blocks[beside],
      caption = b === undefined || b.kind !== 'paragraph' ? undefined : captionIn(doc, b.id, b.element)
    if (caption !== undefined) return caption
  }
  return undefined
}
export const seriesName = (label: string): string => label.trim().replaceAll(/[^\p{L}\p{N}]+/gu, '_')
export function nextNumber(doc: DocReader, series: string, before: number): number {
  let count = 1
  for (const b of doc.blocks.slice(0, before))
    if (b.kind === 'paragraph' && doc.holds(b.element).fields)
      count += fieldSeats(b.element).filter(
        (f) => fieldName(f.code) === 'SEQ' && fieldWords(f.code)[1] === series,
      ).length
  return count
}
export function captionedAt(doc: DocReader, address: string): FoundBlock | Invalid {
  const at = found(doc, address)
  if (isRefusal(at)) return at
  if (!canHaveCaption(doc, at)) return refuse('invalid', `${address} is not a table, a picture or a chart`)
  return doc.blockAt(at.id) === undefined
    ? refuse(
        'invalid',
        'A caption belongs to a table or a picture in the text, not inside a table, a header or a footnote',
      )
    : at
}
