import { same } from './same.ts'
import { listOf, record, type Refusal } from '@office/core'
import { Schema } from 'effect'
import { moveFormula, storeFormula } from '../calculator/formula-text.ts'
import type { Box } from '../model/address.ts'
import { areaIn, boxIn, meet, shifted, sizeOf } from '../model/boxes.ts'
import type { Area, Cell } from '../model/cell.ts'
import { ColumnKey, Index, RowKey, SheetId, index } from '../model/ids.ts'
import { CellStyle } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { ResultsTaken, type BecameValues } from './became-values.ts'
import { lastingScalar } from './lasting.ts'
import type { Recording } from './recording.ts'
import type { Content } from './step.ts'
import type { RefusesFormula } from './new-formulas.ts'
import { Write } from './writes.ts'
import { MayGo } from './links-may-go.ts'
import type { Spot } from './writing.ts'
import { growTables, putWrites } from './put-writes.ts'
import { Arriving } from './table-growth.ts'

export const Styled = record({ row: RowKey, column: ColumnKey, style: Index })
export const Looks = record({ styles: listOf(CellStyle), cells: listOf(Styled) })
export type Looks = typeof Looks.Type
export const Pasted = record({
  sheet: SheetId,
  writes: listOf(Write),
  looks: Schema.optional(Looks),
  linksMayGo: Schema.optional(MayGo),
  linksStay: Schema.optional(Schema.Boolean),
  taken: Schema.optional(ResultsTaken),
})
export type Pasted = typeof Pasted.Type

export class LookList {
  readonly #styles: CellStyle[] = []
  readonly #numbers = new Map<string, Index>()
  readonly #cells: (typeof Styled.Type)[] = []
  readonly add = (book: WorkbookReader, spot: Pick<Write, 'row' | 'column'>, style: number, keep?: CellStyle): void => {
    const key = keep === undefined ? String(style) : [style, keep.locked, keep.hidden].join('/')
    const known = this.#numbers.get(key),
      number = known ?? index(this.#styles.length)
    if (known === undefined) {
      const look = book.style(style)
      const next = keep === undefined ? look : { ...look, locked: keep.locked, hidden: keep.hidden }
      this.#styles.push(next)
      this.#numbers.set(key, number)
    }
    if (keep !== undefined && same(this.#styles[number], keep)) return
    this.#cells.push({ row: spot.row, column: spot.column, style: number })
  }
  get looks(): Looks | undefined {
    return this.#cells.length === 0 ? undefined : { styles: this.#styles, cells: this.#cells }
  }
}
export interface Taken {
  readonly has: (spot: Spot) => boolean
  readonly box: Box | undefined
}
export interface Shift {
  readonly by: { readonly rows: number; readonly columns: number }
  readonly from: SheetReader
  readonly to: SheetReader
  readonly taken: Taken
  readonly values: BecameValues
  readonly refused: RefusesFormula
}
const movedBox = ({ by, from, to, taken }: Shift, area: Area): Area | undefined => {
  const box = boxIn(from, area),
    part = box === undefined || taken.box === undefined ? undefined : meet(box, taken.box)
  return part === undefined ? undefined : areaIn(to, shifted(part, by.rows, by.columns))
}
function followerContent(spot: Spot, owner: Spot, shift: Shift): Content {
  const { formula } = shift.from.cell(owner.row, owner.column) ?? {},
    taken = shift.taken.has(owner),
    area = taken && formula?.kind === 'array' && formula.area !== undefined ? movedBox(shift, formula.area) : undefined
  return area !== undefined
    ? { result: { state: 'missing' }, spilledFrom: { row: area.fromRow, column: area.fromColumn } }
    : taken && formula?.kind === 'dynamic'
      ? {}
      : shift.values.content(shift.from, spot)
}
export function shiftedContent(
  book: WorkbookReader,
  cell: Cell | undefined,
  spot: Spot,
  shift: Shift,
): Content | Refusal<'invalid' | 'unsupported'> {
  if (cell === undefined) return {}
  if (cell.spilledFrom !== undefined) return followerContent(spot, cell.spilledFrom, shift)
  if (cell.formula === undefined)
    return {
      ...(cell.typed === null ? {} : { typed: lastingScalar(cell.typed) }),
      ...(cell.rich === undefined ? {} : { rich: cell.rich }),
    }
  if (cell.formula.kind === 'data_table') return shift.values.content(shift.from, spot)
  const { by, from, to } = shift,
    one = { fromRow: spot.row, toRow: spot.row, fromColumn: spot.column, toColumn: spot.column },
    area =
      cell.formula.kind === 'array'
        ? (movedBox(shift, cell.formula.area ?? one) ??
          movedBox({ ...shift, taken: { ...shift.taken, box: boxIn(from, one) } }, one))
        : undefined
  const formula = { ...moveFormula({ ...cell.formula, area: undefined }, by, { book, from, to }), area },
    wrong = shift.refused(formula, to.id)
  return wrong ?? { formula: storeFormula(formula) }
}
export function paste(to: Recording, { sheet, writes, looks, linksStay }: Pasted): void {
  const arriving = Arriving.of(to.sheet(sheet), writes),
    numbers = (looks?.styles ?? []).map(to.book.numberOfStyle)
  for (const { row, column, style } of looks?.cells ?? []) {
    const number = numbers[style]
    if (number !== undefined) to.style(sheet, row, column, number)
  }
  putWrites(to, sheet, writes, linksStay)
  growTables(to, sheet, arriving)
}
export const fits = (source: Box, target: Box): { readonly down: number; readonly across: number } => {
  const from = sizeOf(source),
    to = sizeOf(target)
  return {
    down: to.rows % from.rows === 0 ? to.rows / from.rows : 1,
    across: to.columns % from.columns === 0 ? to.columns / from.columns : 1,
  }
}
