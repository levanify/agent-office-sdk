import { Schema } from 'effect'
import { LinksMayGo } from './inputs.ts'
import { LinkInput, type Link } from '@office/draw'
import { taking, placeFrom, refuse, type NonEmpty, type Refusal, type Touch } from '@office/core'
import { quotedSheet, readSpot, writeBox } from '../model/address.ts'
import { sizeOf } from '../model/boxes.ts'
import { placeOfCell, readAreaName } from '../model/place.ts'
import { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { putWrites } from './put-writes.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { Recording } from './recording.ts'
import { missing, saysNo } from './refusing.ts'
import { coming, Touches } from './touching.ts'
import type { MayGo } from './links-may-go.ts'
import { whyNotWrite, type Spot, type WriteReason } from './writing.ts'

export interface LinkSpot extends Spot {
  readonly sheet: SheetId
}
export function spotOfLink(at: string): LinkSpot | undefined {
  const named = readAreaName(at)
  return named?.rows === undefined ||
    named.columns === undefined ||
    named.rows.from !== named.rows.to ||
    named.columns.from !== named.columns.to
    ? undefined
    : { sheet: Schema.decodeUnknownSync(SheetId)(named.sheet), row: named.rows.from, column: named.columns.from }
}
export function whyNotLinked(
  book: WorkbookReader,
  links: readonly Pick<Link, 'at'>[],
  linksMayGo: MayGo,
): Refusal<WriteReason> | undefined {
  for (const link of links) {
    const at = spotOfLink(link.at),
      why = at === undefined ? missing('That cell') : saysNo(whyNotWrite(book, at.sheet, [at], { linksMayGo }))
    if (why !== undefined) return why
  }
  return undefined
}
export function putLinks(to: Recording, links: readonly Link[]): void {
  to.citedLinks(links.map((l) => [l.id, undefined]))
  for (const link of links) {
    const at = spotOfLink(link.at)
    if (at === undefined) continue
    const sheet = to.sheet(at.sheet),
      style = sheet.cell(at.row, at.column)?.style ?? inheritedStyle(sheet, at.row, at.column),
      look = to.book.style(style),
      format = link.ownFormat ?? link.format
    putWrites(to, at.sheet, [{ row: at.row, column: at.column, content: { typed: link.value } }])
    if (format !== undefined && format !== look.numberFormat)
      to.style(at.sheet, at.row, at.column, to.book.numberOfStyle({ ...look, numberFormat: format }))
  }
  to.citedLinks(links.map((l) => [l.id, l]))
}
export function linkedTouches(
  book: WorkbookReader,
  links: readonly Pick<Link, 'at' | 'value' | 'format' | 'ownFormat'>[],
): NonEmpty<Touch> {
  const touches = new Touches(book)
  for (const link of links) {
    const at = spotOfLink(link.at),
      sheet = at === undefined ? undefined : book.sheet(at.sheet),
      format = link.ownFormat ?? link.format
    if (at === undefined || sheet === undefined) continue
    touches.contents(at.sheet, [coming(at.row, at.column, { typed: link.value })])
    if (
      format !== undefined &&
      format !==
        book.style(sheet.cell(at.row, at.column)?.style ?? inheritedStyle(sheet, at.row, at.column)).numberFormat
    )
      for (const what of ['format', 'meaning'] as const) touches.writes(placeOfCell(at.sheet, at.row, at.column), what)
  }
  return touches.done({ uses: placeFrom('links'), what: 'existence' })
}
export const withPlaces = (book: WorkbookReader, links: readonly Link[]): readonly Link[] =>
  links.map((l) => ({ ...l, at: book.margin.links.find((x) => x.id === l.id)?.at ?? l.at }))
export interface SourceCell {
  readonly row: number
  readonly column: number
  readonly address: string
}
export function sourceCells(address: string): readonly SourceCell[] | Refusal<'invalid'> {
  const spot = readSpot(address),
    box = spot?.whole === 'cells' ? spot.box : undefined
  if (box === undefined) return [{ row: 0, column: 0, address }]
  const { rows, columns } = sizeOf(box),
    sheet = spot?.sheet === undefined ? '' : `${quotedSheet(spot.sheet)}!`
  if (rows * columns > 1_000) return refuse('invalid', 'Link at most 1,000 numbers at a time')
  return Array.from({ length: rows * columns }, (_, i) => {
    const row = Math.floor(i / columns),
      column = i % columns,
      at = {
        fromRow: box.fromRow + row,
        toRow: box.fromRow + row,
        fromColumn: box.fromColumn + column,
        toColumn: box.fromColumn + column,
      }
    return { row, column, address: `${sheet}${writeBox(at)}` }
  })
}
export const LinkCells = taking({
  ...LinkInput.fields,
  at: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
    description: 'The cell for the first number, such as Revenue!C12',
  }),
  address: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
    description: 'One cell of the other file or a range, such as Model!C12:E14',
  }),
  linksMayGo: LinksMayGo,
})
