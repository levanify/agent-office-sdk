import { isRefusal, refuse, type Refusal } from '@office/core'
import type { SeenPage, TextSpot, Turns } from '@office/draw'
import type { DocumentPages } from '../layout/document-pages.ts'
import type { PageText } from '../layout/things-on-page.ts'
import type { DocReader } from '../model/doc.ts'
import { objectCharacter } from '../model/inline.ts'
import { addressOfBlock, found, linksIn } from '../model/targets.ts'
import { kindOfBlock } from './block-words.ts'
import { partOf } from './reach.ts'
import { pages } from './shown-pages.ts'

const least = 12, holdsMore = 'This paragraph holds a picture or a footnote. Change it in the full editor'
function spotOf(doc: DocReader, { block, frame, wording }: PageText): readonly TextSpot[] {
  const element = doc.find(block)
  if (element?.name !== 'w:p') return []
  const { text } = doc.inline(element), holds = text.includes(objectCharacter)
  return [{ id: block, place: addressOfBlock(doc, element), kind: kindOfBlock(doc, block, element), frame: { ...frame, width: Math.max(frame.width, least), height: Math.max(frame.height, least) }, text, wording, ...(linksIn([element]).length === 0 ? {} : { linked: true }), ...(holds ? { why: holdsMore } : {}) }]
}
const turnsOf = (index: number, of: number): Turns => ({ number: index + 1, of, ...(index === 0 ? {} : { before: `page ${index}` }), ...(index + 1 >= of ? {} : { after: `page ${index + 2}` }) })
export function seenPage(doc: DocReader, asked: string | undefined, all: DocumentPages): SeenPage | Refusal {
  const place = partOf(doc, asked), shown = pages(doc, place, all), drawing = isRefusal(shown) ? undefined : shown.page(0)
  if (isRefusal(shown)) return shown
  const index = Array.from({ length: all.count }, (_, i) => i).find((i) => all.page(i) === drawing)
  if (drawing === undefined || index === undefined) return refuse('invalid', 'This document has no pages')
  const at = place === undefined || /^\s*page\s+\d+\s*$/i.test(place) ? undefined : found(doc, place)
  return {
    kind: 'page', place: `page ${index + 1}`, name: drawing.title, page: drawing, media: all.media, turns: turnsOf(index, all.count), ...(at === undefined || isRefusal(at) ? {} : { about: at.id }),
    spots: all.textsOn(index).flatMap((text) => spotOf(doc, text)),
  }
}
