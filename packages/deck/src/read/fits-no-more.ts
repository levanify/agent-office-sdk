import { Schema } from 'effect'
import { UserText, type Recorded } from '@office/core'
import { ParagraphCache, type FontBook, type Frame } from '@office/draw'
import { drawPage, type PlacedShape } from '../layout/draw-page.ts'
import { hasWords, textExcess } from '../layout/shape-text.ts'
import type { DeckReader } from '../model/deck.ts'
import { outline } from '../model/position.ts'
import { shapesOn, type ShapeView } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { beforeIt } from './seen-changes.ts'

export interface Misfit {
  readonly place: string
  readonly error: string
}
interface Found {
  readonly key: string
  readonly at: string
  readonly error: 'outside' | 'cut off' | 'too much text' | 'too wide' | { readonly covers: string }
}
interface Laid {
  readonly shape: PlacedShape
  readonly view: ShapeView
  readonly box: Frame
  readonly words: Frame | undefined
  readonly solid: boolean
}
const little = 1,
  enough = 3,
  mostSlides = 40
const solidKinds: ReadonlySet<string> = new Set(['picture', 'chart', 'table'])

const share = (a: Frame, b: Frame): boolean =>
  Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x) > enough &&
  Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y) > enough
const isInside = (a: Frame, b: Frame): boolean =>
  a.x >= b.x - little &&
  a.y >= b.y - little &&
  a.x + a.width <= b.x + b.width + little &&
  a.y + a.height <= b.y + b.height + little
function wordsOf({ position, text }: PlacedShape, box: Frame): Frame | undefined {
  if (text === undefined || !hasWords(text.paragraphs)) return undefined
  const { lines } = text.layout
  if (position.rotation !== 0 || position.flipV || text.settings.turn !== 0 || lines.length === 0) return box
  const left = Math.min(...lines.map((l) => l.left + l.line.x)),
    right = Math.max(...lines.map((l) => l.left + l.line.x + l.line.width)),
    top = Math.min(...lines.map((l) => l.top)),
    bottom = Math.max(...lines.map((l) => l.top + l.line.height))
  return { x: box.x + left, y: box.y + top, width: right - left, height: bottom - top }
}
function laidOn(deck: DeckReader, slide: SlideEntry, cache: ParagraphCache): readonly Laid[] {
  const views = new Map(shapesOn(deck.tree(slide.path)).map((v) => [v.id, v]))
  return (drawPage(deck, slide, cache)?.shapes ?? []).flatMap((shape): readonly Laid[] => {
    const view = shape.id === undefined ? undefined : views.get(shape.id),
      { x, y, width, height } = outline(shape.position),
      box = { x, y, width, height }
    return view === undefined
      ? []
      : [{ shape, view, box, words: wordsOf(shape, box), solid: solidKinds.has(view.kind) }]
  })
}
function covered(above: Laid, below: Laid): boolean {
  const [over, under] = [above, below].map((l) => (l.solid ? l.box : l.words))
  const together = above.view.groups[0] !== undefined && above.view.groups[0] === below.view.groups[0]
  return (
    !together &&
    over !== undefined &&
    under !== undefined &&
    share(over, under) &&
    !(below.solid && !above.solid && isInside(over, under))
  )
}
function foundOn(deck: DeckReader, slide: SlideEntry, cache: ParagraphCache): readonly Found[] {
  const laid = laidOn(deck, slide, cache),
    { width, height } = deck.size
  return laid.flatMap((one, i): readonly Found[] => {
    const { shape, box } = one,
      at = shape.place,
      outside = box.x >= width || box.y >= height || box.x + box.width <= 0 || box.y + box.height <= 0,
      cut =
        box.x < -little || box.y < -little || box.x + box.width > width + little || box.y + box.height > height + little
    const excess = one.words !== undefined && shape.text !== undefined ? textExcess(shape.text) : undefined
    const tooMuch = excess !== undefined && excess.height > little && shape.text?.settings.fit !== 'grow'
    const tooWide = excess !== undefined && excess.width > little
    return [
      ...(outside
        ? [{ key: `${at} outside`, at, error: 'outside' as const }]
        : cut
          ? [{ key: `${at} cut off`, at, error: 'cut off' as const }]
          : []),
      ...(tooMuch ? [{ key: `${at} too much`, at, error: 'too much text' as const }] : []),
      ...(tooWide ? [{ key: at + ' too wide', at, error: 'too wide' as const }] : []),
      ...laid
        .slice(0, i)
        .filter((below) => covered(one, below))
        .map((below): Found => ({ key: `${at} ${below.shape.place}`, at, error: { covers: below.shape.place } })),
    ]
  })
}
export function fitsNoMore(after: DeckReader, recorded: Recorded, fonts: FontBook): readonly Misfit[] {
  const before = beforeIt(after, recorded.undo)
  if (before === undefined) return []
  const changed = after.slides
      .filter((s) => {
        const old = before.slide(s.id)
        return old === undefined || before.tree(old.path) !== after.tree(s.path)
      })
      .slice(0, mostSlides),
    cache = new ParagraphCache(fonts)
  return changed.flatMap((slide) => {
    const now = foundOn(after, slide, cache),
      old = now.length === 0 ? undefined : before.slide(slide.id),
      had = new Set(old === undefined ? [] : foundOn(before, old, cache).map((f) => f.key))
    return now
      .filter((f) => !had.has(f.key))
      .flatMap((f): readonly Misfit[] => {
        const place = after.addressOf(Schema.decodeUnknownSync(UserText)(f.at)),
          other =
            typeof f.error === 'string'
              ? undefined
              : after.addressOf(Schema.decodeUnknownSync(UserText)(f.error.covers))
        if (place === undefined || (typeof f.error !== 'string' && other === undefined)) return []
        return [
          {
            place,
            error:
              f.error === 'outside'
                ? 'Outside the slide'
                : f.error === 'cut off'
                  ? 'Cut off at the edge of the slide'
                  : f.error === 'too much text'
                    ? 'Text does not fit its height'
                    : f.error === 'too wide'
                      ? 'Text does not fit its width'
                      : `Covers ${other ?? ''}`,
          },
        ]
      })
  })
}
