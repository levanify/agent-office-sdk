import { countedCell } from '../calculator/shown-digits.ts'
import { listOf, record, type Refusal } from '@office/core'
import { z } from 'zod'
import { moveFormula, storeFormula } from '../calculator/formula-text.ts'
import type { Box } from '../model/address.ts'
import { areaIn, boxIn, meet, shifted, sizeOf } from '../model/boxes.ts'
import type { Area, Cell } from '../model/cell.ts'
import { ColumnKey, Index, RowKey, SheetId, index } from '../model/ids.ts'
import { CellStyle } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { lastingScalar } from './lasting.ts'
import type { Recording } from './recording.ts'
import type { Content } from './step.ts'
import { cannotCalculate, Write } from './writes.ts'
import { MayGo } from './links-may-go.ts'
import { spotName, type Spot, type WhyNot } from './writing.ts'
import { growTables, putWrites } from './put-writes.ts'
import { filledNow } from './writes.ts'

export const Styled = record({ row: RowKey, column: ColumnKey, style: Index })
export const Looks = record({ styles: listOf(CellStyle), cells: listOf(Styled) })
export type Looks = z.infer<typeof Looks>
export const Pasted = record({ sheet: SheetId, writes: listOf(Write), looks: Looks.optional(), linksMayGo: MayGo.optional(), linksStay: z.boolean().optional() })
export type Pasted = z.infer<typeof Pasted>

export class LookList {
  readonly #styles: CellStyle[] = []
  readonly #numbers = new Map<number, Index>()
  readonly #cells: z.infer<typeof Styled>[] = []
  readonly add = (book: WorkbookReader, spot: Pick<Write, 'row' | 'column'>, style: number): void => {
    const known = this.#numbers.get(style), number = known ?? index(this.#styles.length)
    if (known === undefined) { this.#styles.push(book.style(style)); this.#numbers.set(style, number) }
    this.#cells.push({ row: spot.row, column: spot.column, style: number })
  }
  get looks(): Looks | undefined { return this.#cells.length === 0 ? undefined : { styles: this.#styles, cells: this.#cells } }
}
export interface Taken { readonly has: (spot: Spot) => boolean; readonly box: Box | undefined }
export interface Shift { readonly by: { readonly rows: number; readonly columns: number }; readonly from: SheetReader; readonly to: SheetReader; readonly taken: Taken }
const movedBox = ({ by, from, to, taken }: Shift, area: Area): Area | undefined => { const box = boxIn(from, area), part = box === undefined || taken.box === undefined ? undefined : meet(box, taken.box); return part === undefined ? undefined : areaIn(to, shifted(part, by.rows, by.columns)) }
function followerContent(book: WorkbookReader, cell: Cell, owner: Spot, shift: Shift): Content {
  const { formula } = shift.from.cell(owner.row, owner.column) ?? {}, taken = shift.taken.has(owner), area = taken && formula?.kind === 'array' && formula.area !== undefined ? movedBox(shift, formula.area) : undefined
  return area !== undefined ? { result: { state: 'missing' }, spilledFrom: { row: area.fromRow, column: area.fromColumn } } : taken && formula?.kind === 'dynamic' ? {} : frozenContent(book, cell) ?? {}
}
export function shiftedContent(book: WorkbookReader, cell: Cell | undefined, spot: Spot, shift: Shift): Content | Refusal<'unsupported'> {
  if (cell === undefined) return {}
  if (cell.spilledFrom !== undefined) return followerContent(book, cell, cell.spilledFrom, shift)
  if (cell.formula === undefined) return { ...(cell.typed === null ? {} : { typed: lastingScalar(cell.typed) }), ...(cell.rich === undefined ? {} : { rich: cell.rich }) }
  if (cell.formula.kind === 'data_table') return frozenContent(book, cell) ?? {}
  const { by, from, to } = shift, one = { fromRow: spot.row, toRow: spot.row, fromColumn: spot.column, toColumn: spot.column }, area = cell.formula.kind === 'array' ? movedBox(shift, cell.formula.area ?? one) ?? movedBox({ ...shift, taken: { ...shift.taken, box: boxIn(from, one) } }, one) : undefined
  const formula = { ...moveFormula({ ...cell.formula, area: undefined }, by, { book, from, to }), area }, wrong = cannotCalculate(book, formula)
  return wrong ?? { formula: storeFormula(formula) }
}
export function frozenContent(book: WorkbookReader, kept: Cell): Content | undefined {
  const cell = countedCell(book, kept)
  if (cell.result === undefined) return { ...(cell.typed === null ? {} : { typed: lastingScalar(cell.typed) }), ...(cell.rich === undefined ? {} : { rich: cell.rich }) }
  switch (cell.result.state) {
    case 'missing': return undefined
    case 'calculated': case 'saved': return cell.result.value === null ? { typed: lastingScalar(0) } : { typed: lastingScalar(cell.result.value) }
    case 'may_be_old': case 'out_of_date': return cell.result.lastKnown === null ? { typed: lastingScalar(0) } : { typed: lastingScalar(cell.result.lastKnown) }
  }
}
export function whyNotFrozen(sheet: SheetReader, spots: Iterable<Pick<Write, 'row' | 'column'>>, oldIsFine: boolean): WhyNot<'missing_number' | 'unconfirmed'> | undefined {
  for (const spot of spots) {
    const state = sheet.cell(spot.row, spot.column)?.result?.state
    if (state === 'missing') return { reason: 'missing_number', message: `${spotName(sheet, spot)} has no result yet, so there is no number to keep. Wait until it is calculated` }
    if (!oldIsFine && (state === 'may_be_old' || state === 'out_of_date')) return { reason: 'unconfirmed', message: `The number in ${spotName(sheet, spot)} is ${state === 'may_be_old' ? 'saved by another program and may be old' : 'out of date'}. Ask a person, and then add "oldIsFine": true` }
  }
  return undefined
}
export function paste(to: Recording, { sheet, writes, looks, linksStay }: Pasted): void {
  const before = filledNow(to.sheet(sheet), writes), numbers = (looks?.styles ?? []).map(to.book.numberOfStyle)
  for (const { row, column, style } of looks?.cells ?? []) { const number = numbers[style]; if (number !== undefined) to.style(sheet, row, column, number) }
  putWrites(to, sheet, writes, linksStay)
  growTables(to, sheet, writes, before)
}
export const fits = (source: Box, target: Box): { readonly down: number; readonly across: number } => {
  const from = sizeOf(source), to = sizeOf(target)
  return { down: to.rows % from.rows === 0 ? to.rows / from.rows : 1, across: to.columns % from.columns === 0 ? to.columns / from.columns : 1 }
}
