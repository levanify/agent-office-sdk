import { Schema } from 'effect'
import { largest } from '../model/extremes.ts'
import { UserText, isRefusal, refuse, type Refusal } from '@office/core'
import type { Box } from '../model/address.ts'
import { drawingsCalled, type DrawingPlace } from '../model/drawing-place.ts'
import type { Drawing } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { digitOf } from '../model/column-width.ts'
import { Grid } from '../model/sheet-grid.ts'
import { amount } from './lasting.ts'
import { locate } from './where.ts'

export const unitsPerPoint = 12_700
export const units = (points: number): Drawing['anchor']['from']['right'] => amount(Math.round(points * unitsPerPoint))
export function drawingAt(
  book: WorkbookReader,
  address: string,
  wanted: (drawing: Drawing) => boolean,
  what: string,
): DrawingPlace | Refusal<'invalid'> {
  const all = drawingsCalled(book, address),
    [found, second] = all.filter(({ drawing }) => wanted(drawing)),
    [other] = all
  if (found !== undefined && second === undefined) return found
  if (found !== undefined)
    return refuse(
      'invalid',
      `There is more than one ${what} called "${address}". Use its ID, such as ${found.drawing.id}`,
    )
  if (other !== undefined)
    return refuse(
      'invalid',
      `"${other.drawing.name}" is ${other.drawing.kind === 'picture' ? 'a picture' : 'a drawing'}, not a ${what}`,
    )
  const names = book.sheets.flatMap((s) =>
    s.parts.drawings.filter(wanted).map((d) => `${s.name}!${d.name === '' ? d.id : d.name}`),
  )
  return refuse(
    'invalid',
    names.length === 0
      ? `There is no ${what} in this workbook`
      : `There is no ${what} called "${address}". There are: ${names.slice(0, 20).join(', ')}`,
  )
}
export const whyKeptAsItIs = ({ kind, kept, name }: Drawing): Refusal<'not_allowed'> | undefined =>
  kind === 'kept' && kept === undefined
    ? refuse(
        'not_allowed',
        `${name} is an embedded object or a control that is kept as it is in the file. It is shown and cannot be changed`,
      )
    : undefined
export interface Corner {
  readonly sheet: SheetReader
  readonly from: Drawing['anchor']['from']
}
export function cornerAt(
  book: WorkbookReader,
  address: string,
  right = 0,
  down = 0,
): Corner | Refusal<'invalid' | 'deleted' | 'not_allowed'> {
  const place = locate(book, address)
  if (isRefusal(place)) return place
  const { sheet } = place,
    at: Pick<Box, 'fromRow' | 'fromColumn'> = place.whole === 'sheet' ? freeCorner(sheet) : place.box,
    row = sheet.rows.keyAt(at.fromRow),
    column = sheet.columns.keyAt(at.fromColumn)
  if (row === undefined || column === undefined) return refuse('deleted', `"${address}" is not there any more`)
  const from = { row, column, right: units(right), down: units(down) }
  if (right === 0 && down === 0) return { sheet, from }
  const grid = new Grid(sheet, digitOf(book.style(0).font)),
    start = grid.pointOf({ ...from, right: units(0), down: units(0) })
  return {
    sheet,
    from:
      (start === undefined ? undefined : grid.cornerAt({ x: start.x + from.right, y: start.y + from.down })) ?? from,
  }
}
function freeCorner(sheet: SheetReader): Pick<Box, 'fromRow' | 'fromColumn'> {
  const column = Math.min(sheet.columns.length, sheet.used.columns + 2),
    tops = sheet.parts.drawings.flatMap((d) => {
      const row = sheet.rows.positionOf(d.anchor.to?.row ?? d.anchor.from.row) ?? 1,
        across = sheet.columns.positionOf(d.anchor.to?.column ?? d.anchor.from.column) ?? 1
      return across < column ? [] : [d.anchor.to === undefined ? row + 21 : row + 2]
    })
  return { fromRow: Math.min(sheet.rows.length, largest(tops, 2)), fromColumn: column }
}
export function freeName(sheet: SheetReader, word: string): UserText {
  const taken = new Set(sheet.parts.drawings.map((d) => d.name.toLowerCase()))
  let n = 1
  while (taken.has(`${word} ${n}`.toLowerCase())) n++
  return Schema.decodeUnknownSync(UserText)(`${word} ${n}`)
}
