import { listOf, record, type OldNumber } from '@office/core'
import { countedCell } from '../calculator/shown-digits.ts'
import { areaIn, boxIn, compact } from '../model/boxes.ts'
import type { Box } from '../model/address.ts'
import { Area, type Cell, type Result, type Scalar } from '../model/cell.ts'
import { SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { lastingScalar, writtenDown } from './lasting.ts'
import type { Content } from './step.ts'
import type { Touches } from './touching.ts'
import { spotName, type Spot, type WhyNot } from './writing.ts'

export const ResultsTaken = listOf(record({ sheet: SheetId, area: Area }))
export type ResultsTaken = typeof ResultsTaken.Type
const valueOf = (result: Result): Scalar | undefined =>
  result.state === 'missing' ? undefined : 'value' in result ? result.value : result.lastKnown

export class BecameValues {
  readonly #book: WorkbookReader
  readonly #taken = new Map<SheetReader, Box[]>()
  constructor(book: WorkbookReader) {
    this.#book = book
  }
  readonly content = (sheet: SheetReader, spot: Spot): Content => {
    const kept = sheet.cell(spot.row, spot.column),
      cell = kept === undefined ? undefined : this.#counted(sheet, spot, kept)
    if (cell === undefined) return {}
    if (cell.result === undefined)
      return {
        ...(cell.typed === null ? {} : { typed: lastingScalar(cell.typed) }),
        ...(cell.rich === undefined ? {} : { rich: cell.rich }),
      }
    const value = valueOf(cell.result)
    return value === undefined ? {} : { typed: writtenDown(value ?? 0) }
  }
  readonly value = (sheet: SheetReader, spot: Spot): Scalar => {
    const kept = sheet.cell(spot.row, spot.column),
      cell = kept === undefined ? undefined : this.#counted(sheet, spot, kept)
    return cell === undefined ? null : cell.result === undefined ? cell.typed : (valueOf(cell.result) ?? null)
  }
  get taken(): { readonly taken?: ResultsTaken } {
    const all = [...this.#taken].flatMap(([sheet, boxes]) =>
      compact(boxes).flatMap((box) => {
        const area = areaIn(sheet, box)
        return area === undefined ? [] : [{ sheet: sheet.id, area }]
      }),
    )
    return all.length === 0 ? {} : { taken: all }
  }
  #counted(sheet: SheetReader, { row, column }: Spot, cell: Cell): Cell {
    const box =
        cell.result === undefined
          ? undefined
          : boxIn(sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column }),
      list = this.#taken.get(sheet)
    if (box !== undefined) {
      if (list === undefined) this.#taken.set(sheet, [box])
      else list.push(box)
    }
    return countedCell(this.#book, cell)
  }
}
export function whyNotFrozen(
  sheet: SheetReader,
  spots: Iterable<Spot>,
  oldIsFine: boolean,
): WhyNot<'missing_number' | 'unconfirmed'> | undefined {
  const old: OldNumber[] = []
  let first: string | undefined
  for (const spot of spots) {
    const result = sheet.cell(spot.row, spot.column)?.result,
      state = result?.state
    if (state === 'missing')
      return {
        reason: 'missing_number',
        message: `${spotName(sheet, spot)} has no result yet, so there is no number to keep. Wait until it is calculated`,
      }
    if (oldIsFine || (result?.state !== 'may_be_old' && result?.state !== 'out_of_date')) continue
    old.push({
      place: spotName(sheet, spot),
      value: typeof result.lastKnown === 'object' ? (result.lastKnown?.error ?? '') : String(result.lastKnown),
    })
    first ??= `The number in ${spotName(sheet, spot)} is ${state === 'may_be_old' ? 'saved by another program and may be old' : 'out of date'}. Ask a person, and then add "oldIsFine": true`
  }
  return first === undefined ? undefined : { reason: 'unconfirmed', message: first, old }
}
function* resultsIn(sheet: SheetReader, box: Box): Generator<Spot, undefined> {
  const { rows, columns } = sheet.used,
    lastRow = Math.min(box.toRow, rows),
    lastColumn = Math.min(box.toColumn, columns)
  for (let r = box.fromRow; r <= lastRow; r++) {
    const row = sheet.rows.keyAt(r)
    for (let c = box.fromColumn; row !== undefined && c <= lastColumn; c++) {
      const column = sheet.columns.keyAt(c)
      if (column !== undefined) yield { row, column }
    }
  }
  return undefined
}
export function whyNotTaken(
  book: WorkbookReader,
  taken: ResultsTaken | undefined,
  oldIsFine: boolean,
): WhyNot<'missing_number' | 'unconfirmed'> | undefined {
  const old: OldNumber[] = []
  let first: string | undefined
  for (const { sheet, area } of taken ?? []) {
    const on = book.sheet(sheet),
      box = on === undefined ? undefined : boxIn(on, area),
      why = on === undefined || box === undefined ? undefined : whyNotFrozen(on, resultsIn(on, box), oldIsFine)
    if (why?.reason === 'missing_number') return why
    first ??= why?.message
    for (const one of why?.old ?? []) old.push(one)
  }
  return first === undefined ? undefined : { reason: 'unconfirmed', message: first, old }
}
export function usesTaken(touches: Touches, book: WorkbookReader, taken: ResultsTaken | undefined): void {
  for (const { sheet, area } of taken ?? []) {
    const on = book.sheet(sheet),
      box = on === undefined ? undefined : boxIn(on, area)
    if (on !== undefined && box !== undefined)
      for (const what of ['content', 'meaning', 'existence'] as const) touches.boxes(on, [box], 'uses', what)
  }
}
