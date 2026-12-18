import { placesIn, type Place } from '@office/core'
import { writeXml, type Element } from '@office/ooxml'
import { picturesIn, readSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn, rowsOf } from '../model/flow.ts'
import { markOf as markOfText } from '../model/ids.ts'
import { seatOfCell, seatsOf } from '../model/table-grid.ts'
import { markOfTree } from '../model/steps.ts'
import { idOf } from '../model/tree.ts'
import { chartWords, textInside } from './block-words.ts'
import { blockIn } from './places.ts'

function cited(doc: DocReader, e: Element): string {
  const { links, sources } = doc.margin
  if (links.length + sources.length === 0) return ''
  const inside = new Set([idOf(e), ...[...paragraphsIn([e])].map(idOf)]), here = (at: string): boolean => inside.has(readSpot(at)?.block)
  return JSON.stringify([links.filter((l) => here(l.at)).map((l) => [l.id, l.mark, l.state]), sources.filter((s) => here(s.at)).map((s) => [s.id, s.upload, s.web, s.page])])
}
function aroundCell(doc: DocReader, e: Element): string {
  const id = idOf(e), path = id === undefined ? [] : doc.storyOf(id)?.pathTo(id) ?? [], table = path.findLast((x) => x.name === 'w:tbl'), cell = path.findLast((x) => x.name === 'w:tc')
  if (table === undefined || cell === undefined || e === table) return ''
  const seat = seatOfCell(table, cell), rows = rowsOf(table), words = (row: number, column: number): string => { const line = rows[row], there = line === undefined ? undefined : seatsOf(line, row).find((s) => column >= s.column && column < s.column + s.wide); return there === undefined ? '' : textInside(doc, there.cell) }
  return seat === undefined ? '' : JSON.stringify([words(seat.row, 0), words(0, seat.column)])
}
const charts = (doc: DocReader, e: Element): string => [...paragraphsIn([e])].flatMap((p) => { const id = idOf(p); return id === undefined ? [] : picturesIn(doc, p, id).filter((x) => x.chart).map((x) => chartWords(doc, x)) }).join('\n')
export function markOf(doc: DocReader, place: Place): string | undefined {
  const [first = '', ...rest] = placesIn(place), at = blockIn(doc, place)
  if (at !== undefined) return `${place}|${markOfText([markOfTree(at.element), cited(doc, at.element), aroundCell(doc, at.element), charts(doc, at.element)].join('\n'))}`
  const style = first === 'style' ? doc.formatting.sheet.style(rest.join('/'))?.element : undefined
  return first === 'title' ? `${place}|${markOfText(doc.title)}` : style === undefined ? undefined : `${place}|${markOfText(writeXml(style, false))}`
}
