import { isRefusal, refuse, type Refusal } from '@office/core'
import type { ParagraphCache, SeenPage, TextSpot, Turns, Wording } from '@office/draw'
import { drawPage } from '../layout/draw-page.ts'
import { pageDrawing } from '../layout/pages.ts'
import type { PlacedShape } from '../layout/placed-shape.ts'
import type { LaidText } from '../layout/shape-text.ts'
import { anchorOf, shapeAddress, slideAddress } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { placeholderType } from '../model/inherit.ts'
import { marksIn } from '../model/link-fields.ts'
import { outline } from '../model/position.ts'
import { placeholderOf, shapesOn, type ShapeView } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { bodyText } from '../model/text-body.ts'
import { found, partOf } from './places.ts'
import { kindInWords } from './shape-words.ts'

const aligned: Readonly<Record<string, Wording['align']>> = {
    center: 'centre',
    right: 'right',
    justify: 'justify',
    distributed: 'justify',
  },
  least = 14,
  automatic: ReadonlySet<string> = new Set(['dt', 'ftr', 'sldNum'])
const fillsItself = (shape: ShapeView): boolean => {
  const holder = placeholderOf(shape.shown)
  return holder !== undefined && automatic.has(placeholderType(holder))
}
function wordingOf({ paragraphs, scale, settings: { anchor } }: LaidText): Wording {
  const [first] = paragraphs,
    run = first?.runs[0]
  return {
    size: Math.round((run?.size ?? first?.empty.size ?? 18) * scale.font * 10) / 10,
    bold: run?.font.bold === true,
    align: aligned[first?.align ?? ''] ?? 'left',
    ...(anchor === 'top' ? {} : { anchor }),
  }
}
const spotOf = (text: LaidText, its: Pick<TextSpot, 'id' | 'place' | 'kind' | 'frame'>): TextSpot => ({
  ...its,
  text: bodyText(text.body),
  wording: wordingOf(text),
  ...(marksIn(text.body).length === 0 ? {} : { linked: true }),
})
function spotsOf(
  deck: DeckReader,
  slide: SlideEntry,
  drawn: PlacedShape,
  shape: ShapeView | undefined,
): readonly TextSpot[] {
  if (shape === undefined || fillsItself(shape)) return []
  if (drawn.cells !== undefined)
    return drawn.cells.map((cell) =>
      spotOf(cell.text, {
        id: cell.place,
        place:
          deck.addressOf(deck.anchorFor(cell.place) ?? anchorOf({ slide, shape })) ?? shapeAddress(deck, slide, shape),
        kind: 'table cell',
        frame: cell.frame,
      }),
    )
  const { x, y, width, height } = outline(drawn.position),
    tall = Math.max(height, least)
  return drawn.text === undefined
    ? []
    : [
        spotOf(drawn.text, {
          id: drawn.place,
          place: shapeAddress(deck, slide, shape),
          kind: kindInWords(shape),
          frame: { x, y: y - (tall - height) / 2, width: Math.max(width, least), height: tall },
        }),
      ]
}
function turnsOf(deck: DeckReader, at: number): Turns {
  return {
    number: at + 1,
    of: deck.slides.length,
    ...(at === 0 ? {} : { before: `Slide ${at}` }),
    ...(at + 1 >= deck.slides.length ? {} : { after: `Slide ${at + 2}` }),
  }
}
export function seenSlide(deck: DeckReader, asked: string | undefined, cache: ParagraphCache): SeenPage | Refusal {
  const place = partOf(asked),
    at = place === undefined ? undefined : found(deck, place)
  if (isRefusal(at)) return at
  const slide = at?.slide ?? deck.slides[0],
    drawn = slide === undefined ? undefined : drawPage(deck, slide, cache)
  if (slide === undefined || drawn === undefined) return refuse('invalid', 'This deck has no slides')
  const index = deck.slides.findIndex((s) => s.id === slide.id),
    shapes = new Map(shapesOn(deck.tree(slide.path)).map((s) => [s.id, s])),
    name = slideAddress(deck, slide)
  return {
    kind: 'page',
    place: name,
    name,
    page: pageDrawing(deck, index, drawn),
    media: deck.media,
    turns: turnsOf(deck, index),
    ...(at?.shape === undefined ? {} : { about: anchorOf(at) }),
    spots: drawn.shapes.flatMap((s) => spotsOf(deck, slide, s, s.id === undefined ? undefined : shapes.get(s.id))),
  }
}
