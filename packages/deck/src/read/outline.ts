import { skippedSlide } from '../model/slide-visibility.ts'
import { timingOf } from '../model/transition.ts'
import { isRefusal, type Refusal } from '@office/core'
import { anchorOf, shapeAddresses, slideAddress } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { layoutsOf, surroundings } from '../model/inherit.ts'
import { ownPosition } from '../model/moving.ts'
import { onSlide } from '../model/position.ts'
import { shapesOn, type ShapeView } from '../model/shapes.ts'
import { showInWords } from '../model/slide-show.ts'
import { outlineTitle } from '../model/slide-title.ts'
import type { SlideEntry } from '../model/slides.ts'
import { found } from './places.ts'
import { kindInWords, tableRows, wordsOf } from './shape-words.ts'

export interface OutlineEntry {
  readonly place: string
  readonly title: string
  readonly id?: string
}
export const shorter = (text: string, most = 120): string => {
  const line = text.replace(/\s+/g, ' ').trim()
  return line.length > most ? `${line.slice(0, most)}...` : line
}
export function positionInWords(deck: DeckReader, slide: SlideEntry, shape: ShapeView): string {
  const around = surroundings(deck, slide.path),
    own = around === undefined ? undefined : ownPosition(around, shape.element)
  if (own === undefined) return ''
  const { x, y, width, height, rotation } = onSlide(own, shape.groups),
    [a, b, c, d, turn] = [x, y, width, height, rotation].map((n) => String(Math.round(n * 10) / 10))
  return `x ${a}, y ${b}, width ${c}, height ${d}${rotation === 0 ? '' : `, turned ${turn} degrees`}`
}
function slideEntry(deck: DeckReader, slide: SlideEntry): OutlineEntry {
  const layout = deck.related(slide.path, 'slideLayout'),
    named = layoutsOf(deck).find((l) => l.path === layout)?.name,
    section = deck.sections.find((s) => s.id === slide.section)?.name,
    title = outlineTitle(deck, slide)
  const { transition, transitionSpeed, advanceMs } = timingOf(deck.tree(slide.path))
  const more = [
    ...(advanceMs === undefined || advanceMs === null ? [] : ['advance after ' + advanceMs + ' ms']),
    ...(transition === 'none' ? [] : [(transitionSpeed ?? 'fast') + ' ' + (transition ?? 'imported effect')]),
    ...(named === undefined ? [] : [`layout ${named}`]),
    ...(section === undefined ? [] : [`section ${section}`]),
    ...(skippedSlide(deck.tree(slide.path)) ? ['hidden'] : []),
  ]
  return {
    place: slideAddress(deck, slide),
    id: slide.id,
    title: `${title === '' ? 'No title' : shorter(title, 200)}${more.length === 0 ? '' : ` (${more.join(', ')})`}`,
  }
}
function shapeEntry(
  deck: DeckReader,
  slide: SlideEntry,
  shape: ShapeView,
  original: boolean,
  addressFor: (shape: ShapeView) => string,
): OutlineEntry {
  const size =
      shape.kind === 'table'
        ? ` with ${tableRows(shape).length} rows and ${tableRows(shape)[0]?.length ?? 0} columns`
        : '',
    words = shape.kind === 'table' ? '' : shorter(wordsOf(deck, slide, shape, original)),
    place = positionInWords(deck, slide, shape)
  return {
    place: addressFor(shape),
    id: anchorOf({ slide, shape }),
    title: `${kindInWords(shape)}${size}${shape.hidden ? ', hidden' : ''}${place === '' ? '' : `, at ${place}`}${words === '' ? '' : `: ${words}`}`,
  }
}
export function outlineOf(
  deck: DeckReader,
  place: string | undefined,
  original = false,
): readonly OutlineEntry[] | Refusal<'invalid'> {
  if (place === undefined) {
    const names = [...new Set(layoutsOf(deck).map((l) => l.name))],
      { width, height } = deck.size,
      show = showInWords(deck)
    return [
      ...deck.slides.map((slide) => slideEntry(deck, slide)),
      {
        place: 'Deck',
        title: `Slides are ${Math.round(width * 10) / 10} by ${Math.round(height * 10) / 10} points. Layouts: ${names.join(', ')}${show === '' ? '' : `. ${show}`}`,
      },
    ]
  }
  const at = found(deck, place)
  if (isRefusal(at)) return at
  const addressFor = shapeAddresses(deck, at.slide)
  return at.shape === undefined
    ? [
        slideEntry(deck, at.slide),
        ...shapesOn(deck.tree(at.slide.path)).map((shape) => shapeEntry(deck, at.slide, shape, original, addressFor)),
      ]
    : [shapeEntry(deck, at.slide, at.shape, original, addressFor)]
}
