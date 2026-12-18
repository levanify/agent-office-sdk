import type { Place } from '@office/core'
import { bytesOfText, writeXml, type Element } from '@office/ooxml'
import { placeAt } from '../model/address.ts'
import { cellPlace } from '../model/cells.ts'
import { bodyIn } from '../model/shape-body.ts'
import type { DeckReader } from '../model/deck.ts'
import { contentMark } from '../model/encoding.ts'
import { markStretch } from '../model/link-fields.ts'
import { notesOf } from '../model/notes.ts'
import { shapesOn } from '../model/shapes.ts'
import { outlineTitle } from '../model/slide-title.ts'
import { tableIn } from '../model/table-ids.ts'
import { bodyText } from '../model/text-body.ts'
import { lookOfShape, tableRows } from './shape-words.ts'

const xml = (e: Element | undefined): string => (e === undefined ? '' : writeXml(e, false))
function cited({ margin }: DeckReader, place: string): string {
  const here = (at: string): boolean => at === place || at.startsWith(`${place}/`) || place.startsWith(`${at}/`)
  return JSON.stringify([margin.links.filter((l) => here(l.at)).map((l) => [l.id, l.mark, l.state]), margin.sources.filter((s) => here(s.at)).map((s) => [s.id, s.upload, s.web, s.page])])
}
export function markOf(deck: DeckReader, place: Place): string | undefined {
  const at = placeAt(deck, place)
  if (at === undefined) return undefined
  const { slide, shape, cell, mark, notes } = at, body = shape === undefined ? undefined : bodyIn(shape, cell)
  const content = (): string | undefined => {
    if (notes) return notesOf(deck, slide.path)
    if (shape === undefined) return shapesOn(deck.tree(slide.path)).filter((s) => s.seat.group === undefined).map((s) => lookOfShape(deck, slide, s)).join('\n')
    if (mark !== undefined) { const stretch = body === undefined ? undefined : markStretch(body, mark); return stretch === undefined ? undefined : `${bodyText(body)}|${stretch.from}|${stretch.to}` }
    if (cell === undefined) return lookOfShape(deck, slide, shape)
    const table = tableIn(shape.shown), found = table === undefined ? undefined : cellPlace(table, cell)
    const rows = tableRows(shape)
    return found === undefined ? undefined : JSON.stringify([xml(found.element), rows[found.at.row]?.[0], rows[0]?.[found.at.column]])
  }
  const text = content()
  return text === undefined ? undefined : `${place}|${contentMark(bytesOfText(`${outlineTitle(deck, slide)}\n${text}\n${cited(deck, place)}`))}`
}
