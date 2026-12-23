import { skippedSlide } from '../model/slide-visibility.ts'
import { writeXml, type Element } from '@office/ooxml'
import { bodyIn } from '../model/shape-body.ts'
import { anchorOf, shapeAddress, slideAddress } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { shapesOn, type ShapeView } from '../model/shapes.ts'
import { numberedOn } from '../model/slide-numbers.ts'
import { outlineTitle } from '../model/slide-title.ts'
import type { SlideEntry } from '../model/slides.ts'
import { columnIds, rowIds, tableIn } from '../model/table-ids.ts'
import { bodyText } from '../model/text-body.ts'
import { positionInWords } from './outline.ts'
import { kindInWords, lookOfShape, wordsOf } from './shape-words.ts'

export interface Difference {
  readonly place: string
  readonly textBefore?: string
  readonly textAfter?: string
}
interface Side {
  readonly deck: DeckReader
  readonly slide: SlideEntry
  readonly shape: ShapeView
}
const look = ({ deck, slide, shape }: Side): string => lookOfShape(deck, slide, shape)
const drawn = (deck: DeckReader, slide: SlideEntry, page: Element): string =>
  writeXml(numberedOn(deck, slide, page), false)
const said = ({ deck, slide, shape }: Side): string => {
  const words = wordsOf(deck, slide, shape)
  return words === '' ? `A ${kindInWords(shape)}` : words
}
function cellsOf({ deck, slide, shape }: Side): ReadonlyMap<string, { readonly place: string; readonly text: string }> {
  const table = tableIn(shape.shown)
  return new Map(
    table === undefined
      ? []
      : rowIds(table).flatMap((row) =>
          columnIds(table).map((column) => {
            const at = anchorOf({ slide, shape, cell: { row, column } })
            return [at, { place: deck.addressOf(at) ?? '', text: bodyText(bodyIn(shape, { row, column })) }] as const
          }),
        ),
  )
}
function ofShape(a: Side, b: Side): readonly Difference[] {
  if (look(a) === look(b)) return []
  const place = shapeAddress(b.deck, b.slide, b.shape),
    found: Difference[] = []
  if (a.shape.kind === 'table' && b.shape.kind === 'table') {
    const before = cellsOf(a),
      after = cellsOf(b)
    for (const key of new Set([...before.keys(), ...after.keys()])) {
      const x = before.get(key),
        y = after.get(key)
      if (x?.text !== y?.text)
        found.push({
          place: y?.place ?? x?.place ?? place,
          ...(x === undefined ? {} : { textBefore: x.text }),
          ...(y === undefined ? {} : { textAfter: y.text }),
        })
    }
  } else if (said(a) !== said(b)) found.push({ place, textBefore: said(a), textAfter: said(b) })
  const was = positionInWords(a.deck, a.slide, a.shape),
    is = positionInWords(b.deck, b.slide, b.shape)
  if (was !== is) found.push({ place, textBefore: `At ${was}`, textAfter: `At ${is}` })
  return found.length > 0 ? found : [{ place, textAfter: 'Looks different' }]
}
function ofSlide(before: DeckReader, after: DeckReader, a: SlideEntry, b: SlideEntry): readonly Difference[] {
  const old = new Map(shapesOn(before.tree(a.path)).map((s) => [s.id, s])),
    now = shapesOn(after.tree(b.path)),
    here = new Set(now.map((s) => s.id)),
    found: Difference[] = []
  for (const shape of now) {
    const was = old.get(shape.id),
      side: Side = { deck: after, slide: b, shape }
    if (was === undefined) found.push({ place: shapeAddress(after, b, shape), textAfter: said(side) })
    else if (shape.kind !== 'group') found.push(...ofShape({ deck: before, slide: a, shape: was }, side))
  }
  for (const [id, shape] of old)
    if (!here.has(id))
      found.push({ place: shapeAddress(before, a, shape), textBefore: said({ deck: before, slide: a, shape }) })
  const tree = before.tree(a.path),
    next = after.tree(b.path)
  if (skippedSlide(tree) !== skippedSlide(next))
    found.push({
      place: slideAddress(after, b),
      textBefore: skippedSlide(tree) ? 'Hidden' : 'Shown',
      textAfter: skippedSlide(next) ? 'Hidden' : 'Shown',
    })
  if (
    found.length === 0 &&
    tree !== undefined &&
    next !== undefined &&
    drawn(before, a, tree) !== drawn(after, b, next)
  )
    found.push({ place: slideAddress(after, b), textAfter: 'Looks different' })
  return found
}
export function differences(before: DeckReader, after: DeckReader): readonly Difference[] {
  const old = new Map(before.slides.map((s) => [s.id, s])),
    here = new Set(after.slides.map((s) => s.id)),
    title = (deck: DeckReader, s: SlideEntry): string => {
      const text = outlineTitle(deck, s)
      return text === '' ? 'A slide without a title' : text
    }
  const stay = before.slides.filter((s) => here.has(s.id)).map((s) => s.id),
    order = after.slides.filter((s) => old.has(s.id)).map((s) => s.id),
    moved =
      stay.join() === order.join()
        ? []
        : [
            {
              place: 'the order of the slides',
              textBefore: stay.map((id) => `Slide ${before.numberOf(id)}`).join(', '),
              textAfter: order.map((id) => `Slide ${before.numberOf(id)}`).join(', '),
            },
          ]
  return [
    ...(before.title === after.title ? [] : [{ place: 'the title', textBefore: before.title, textAfter: after.title }]),
    ...before.slides
      .filter((s) => !here.has(s.id))
      .map((s) => ({ place: slideAddress(before, s), textBefore: title(before, s) })),
    ...moved,
    ...after.slides.flatMap((s) => {
      const was = old.get(s.id)
      return was === undefined
        ? [{ place: slideAddress(after, s), textAfter: title(after, s) }]
        : ofSlide(before, after, was, s)
    }),
  ]
}
