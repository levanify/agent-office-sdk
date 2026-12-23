import type { Place } from '@office/core'
import { bytesOfText, writeXml, type Element } from '@office/ooxml'
import { placeAt } from '../model/address.ts'
import { cellPlace } from '../model/cells.ts'
import { bodyIn } from '../model/shape-body.ts'
import type { DeckReader } from '../model/deck.ts'
import { contentMark } from '../model/encoding.ts'
import { markStretch } from '../model/link-fields.ts'
import { notesOf } from '../model/notes.ts'
import type { ShapeId } from '../model/ids.ts'
import { shapesOn, type ShapeView } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { outlineTitle } from '../model/slide-title.ts'
import { tableIn } from '../model/table-ids.ts'
import { bodyText } from '../model/text-body.ts'
import { lookOfShape, tableRows } from './shape-words.ts'

const xml = (e: Element | undefined): string => (e === undefined ? '' : writeXml(e, false))
function cited({ margin }: DeckReader, place: string): string {
  const here = (at: string): boolean => at === place || at.startsWith(`${place}/`) || place.startsWith(`${at}/`)
  return JSON.stringify([
    margin.links.filter((l) => here(l.at)).map((l) => [l.id, l.mark, l.state]),
    margin.sources.filter((s) => here(s.at)).map((s) => [s.id, s.upload, s.web, s.page]),
  ])
}
interface KnownSlide {
  readonly title: string
  readonly shapes: ReadonlyMap<ShapeId, ShapeView>
}
export function marker(deck: DeckReader): (place: Place) => string | undefined {
  const slides = new Map<string, KnownSlide>()
  const known = (slide: SlideEntry): KnownSlide => {
    const before = slides.get(slide.id)
    if (before !== undefined) return before
    const now = {
      title: outlineTitle(deck, slide),
      shapes: new Map(shapesOn(deck.tree(slide.path)).map((s) => [s.id, s])),
    }
    slides.set(slide.id, now)
    return now
  }
  return (place) => markIn(deck, place, known)
}
export const markOf = (deck: DeckReader, place: Place): string | undefined => marker(deck)(place)
function markIn(deck: DeckReader, place: Place, known: (slide: SlideEntry) => KnownSlide): string | undefined {
  const at = placeAt(deck, place, (slide, id) => known(slide).shapes.get(id))
  if (at === undefined) return undefined
  const { slide, shape, cell, mark, notes } = at,
    body = shape === undefined ? undefined : bodyIn(shape, cell)
  const content = (): string | undefined => {
    if (notes) return notesOf(deck, slide.path)
    if (shape === undefined)
      return shapesOn(deck.tree(slide.path))
        .filter((s) => s.seat.group === undefined)
        .map((s) => lookOfShape(deck, slide, s))
        .join('\n')
    if (mark !== undefined) {
      const stretch = body === undefined ? undefined : markStretch(body, mark)
      return stretch === undefined ? undefined : `${bodyText(body)}|${stretch.from}|${stretch.to}`
    }
    if (cell === undefined) return lookOfShape(deck, slide, shape)
    const table = tableIn(shape.shown),
      found = table === undefined ? undefined : cellPlace(table, cell)
    const rows = tableRows(shape)
    return found === undefined
      ? undefined
      : JSON.stringify([xml(found.element), rows[found.at.row]?.[0], rows[0]?.[found.at.column]])
  }
  const text = content()
  return text === undefined
    ? undefined
    : `${place}|${contentMark(bytesOfText(`${known(slide).title}\n${text}\n${cited(deck, place)}`))}`
}
