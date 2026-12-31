import { Schema } from 'effect'
import { UserText } from '@office/core'
import type { PlaceInFile } from '@office/draw/editor'
import type { Area } from '../model/cell.ts'
import { drawingsCalled, drawingWithId, type DrawingPlace } from '../model/drawing-place.ts'
import { areaName, placeOfCell, readAreaName } from '../model/place.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { oneCell, type Choice, type ChoiceKeys, type Pick, type Spot, type SpotKeys } from './states/choosing.ts'

export const keysOfSpot = (sheet: SheetReader, { row, column }: Spot): SpotKeys => ({
  row: sheet.rows.keyAt(row),
  column: sheet.columns.keyAt(column),
})
export function keysOfChoice(sheet: SheetReader, { active, picks: [first, ...rest], current }: Choice): ChoiceKeys {
  const keys = (pick: Pick): ChoiceKeys['picks'][0] => ({
    from: keysOfSpot(sheet, pick.from),
    to: keysOfSpot(sheet, pick.to),
    pick,
  })
  return { active: keysOfSpot(sheet, active), picks: [keys(first), ...rest.map(keys)], current }
}
export function spotOfKeys(sheet: SheetReader, { row, column }: SpotKeys): Spot | undefined {
  const r = row === undefined ? undefined : sheet.rows.positionOf(row),
    c = column === undefined ? undefined : sheet.columns.positionOf(column)
  return r === undefined || c === undefined ? undefined : { row: r, column: c }
}
function near(sheet: SheetReader, { row, column }: SpotKeys, way: 'down' | 'up'): Spot {
  const r =
      row === undefined
        ? undefined
        : (sheet.rows.nearest(row, way) ?? sheet.rows.nearest(row, way === 'down' ? 'up' : 'down')),
    c =
      column === undefined
        ? undefined
        : (sheet.columns.nearest(column, way) ?? sheet.columns.nearest(column, way === 'down' ? 'up' : 'down'))
  return {
    row: r === undefined ? 1 : (sheet.rows.positionOf(r) ?? 1),
    column: c === undefined ? 1 : (sheet.columns.positionOf(c) ?? 1),
  }
}
export function choiceOfKeys(sheet: SheetReader, { active, picks: [first, ...rest], current }: ChoiceKeys): Choice {
  const moved = ({ from, to, pick }: ChoiceKeys['picks'][0]): Pick => {
    const down = pick.from.row <= pick.to.row,
      right = pick.from.column <= pick.to.column,
      a = near(sheet, from, down ? 'down' : 'up'),
      b = near(sheet, to, down ? 'up' : 'down')
    const row = down ? Math.max(a.row, b.row) : Math.min(a.row, b.row),
      column = right ? Math.max(a.column, b.column) : Math.min(a.column, b.column)
    const whole = {
      from: {
        row: pick.whole === 'columns' || pick.whole === 'sheet' ? pick.from.row : a.row,
        column: pick.whole === 'rows' || pick.whole === 'sheet' ? pick.from.column : a.column,
      },
      to: {
        row: pick.whole === 'columns' || pick.whole === 'sheet' ? pick.to.row : row,
        column: pick.whole === 'rows' || pick.whole === 'sheet' ? pick.to.column : column,
      },
    }
    return { ...whole, whole: pick.whole }
  }
  const at = near(sheet, active, 'down'),
    one = moved(first)
  return { active: at, picks: [one, ...rest.map(moved)], current }
}
export const placeOfKeys = (sheet: SheetReader, { row, column }: SpotKeys): string | undefined =>
  row === undefined || column === undefined ? undefined : placeOfCell(sheet.id, row, column)
export function placeOfPick(sheet: SheetReader, pick: Pick): string | undefined {
  const a = keysOfSpot(sheet, pick.from),
    b = keysOfSpot(sheet, pick.to)
  if (a.row === undefined || a.column === undefined || b.row === undefined || b.column === undefined) return undefined
  const down = pick.from.row <= pick.to.row,
    right = pick.from.column <= pick.to.column
  const area: Area = {
    fromRow: down ? a.row : b.row,
    toRow: down ? b.row : a.row,
    fromColumn: right ? a.column : b.column,
    toColumn: right ? b.column : a.column,
  }
  return areaName(sheet.id, area, pick.whole)
}
export function pickOfPlace(
  book: WorkbookReader,
  place: string,
): { readonly sheet: SheetReader; readonly pick: Pick } | undefined {
  const named = readAreaName(place.split('/').slice(0, 3).join('/')),
    sheet = named === undefined ? undefined : book.sheets.find((s) => s.id === named.sheet)
  if (named === undefined || sheet === undefined) return undefined
  const { rows, columns, whole } = named,
    one = (key: number | undefined, other: number): number => key ?? other
  const fromRow = one(rows === undefined ? undefined : sheet.rows.positionOf(rows.from), 1),
    fromColumn = one(columns === undefined ? undefined : sheet.columns.positionOf(columns.from), 1)
  if (whole === 'sheet')
    return { sheet, pick: { from: { row: 1, column: 1 }, to: { row: 1, column: 1 }, whole: 'cells' } }
  if (
    (rows !== undefined && sheet.rows.positionOf(rows.from) === undefined) ||
    (columns !== undefined && sheet.columns.positionOf(columns.from) === undefined)
  )
    return undefined
  const toRow = rows === undefined ? sheet.rows.length : one(sheet.rows.positionOf(rows.to), fromRow),
    toColumn = columns === undefined ? sheet.columns.length : one(sheet.columns.positionOf(columns.to), fromColumn)
  return { sheet, pick: { from: { row: fromRow, column: fromColumn }, to: { row: toRow, column: toColumn }, whole } }
}
export function drawingOfPlace(book: WorkbookReader, place: string): DrawingPlace | undefined {
  const byId = drawingWithId(book, place),
    [called, another] = byId === undefined ? drawingsCalled(book, place) : [byId]
  return another === undefined ? called : undefined
}
export function orderOfPlace(book: WorkbookReader, at: string): PlaceInFile | undefined {
  const cells = pickOfPlace(book, at),
    drawn = cells === undefined ? drawingOfPlace(book, at) : undefined,
    sheet = cells?.sheet ?? drawn?.sheet
  if (sheet === undefined) return undefined
  const order =
    cells === undefined
      ? [sheet.rows.length + 1, sheet.parts.drawings.findIndex((d) => d.id === drawn?.drawing.id)]
      : [cells.pick.from.row, cells.pick.from.column]
  return {
    order: [book.sheets.indexOf(sheet), ...order],
    names: [book.addressOf(Schema.decodeUnknownSync(UserText)(at)) ?? sheet.name],
  }
}
export interface Start {
  readonly sheet: SheetReader
  readonly choice: Choice
  readonly drawing: string | undefined
  readonly asked: boolean
}
export function startAt(book: WorkbookReader, place: string | undefined): Start {
  const cells = place === undefined ? undefined : pickOfPlace(book, place),
    drawn = place === undefined || cells !== undefined ? undefined : drawingOfPlace(book, place)
  const sheet = cells?.sheet ?? drawn?.sheet ?? book.sheets.find((s) => s.visibility === 'visible') ?? book.sheets[0]
  if (sheet === undefined) throw new Error('A workbook has at least one sheet')
  return {
    sheet,
    choice:
      cells === undefined
        ? oneCell({ row: 1, column: 1 })
        : { active: cells.pick.from, picks: [cells.pick], current: 0 },
    drawing: drawn?.drawing.id,
    asked: cells !== undefined || drawn !== undefined,
  }
}
