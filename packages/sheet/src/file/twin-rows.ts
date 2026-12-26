import type { Cell, RichText, Typed } from '../model/cell.ts'
import { columnKey, rowKey } from '../model/ids.ts'
import { Sheet, type SheetReader } from '../model/workbook.ts'

export interface Literal {
  readonly value: Typed
  readonly rich: RichText | undefined
}
const isTheSame = ({ typed, rich, formula, result, spilledFrom, style }: Cell, seen: Literal, own: number): boolean =>
  Object.is(typed, seen.value) &&
  style === own &&
  rich === undefined &&
  seen.rich === undefined &&
  formula === undefined &&
  result === undefined &&
  spilledFrom === undefined

export class TwinRows {
  readonly #sheet: Sheet
  readonly #lender: Sheet | undefined
  readonly #cells: Cell[] = []
  readonly #columns: number[] = []
  #row = 0
  #isWhole = false
  constructor(sheet: Sheet, lender: SheetReader | undefined) {
    this.#sheet = sheet
    this.#lender = lender instanceof Sheet ? lender : undefined
  }
  begin(): void {
    this.#isWhole = this.#lender !== undefined
  }
  takes(row: number, column: number, seen: Literal, style: number): boolean {
    if (!this.#isWhole) return false
    const twin = this.#lender?.cell(rowKey(row), columnKey(column))
    if (twin === undefined || !isTheSame(twin, seen, style)) return false
    this.#row = row
    this.#cells.push(twin)
    this.#columns.push(column)
    return true
  }
  putBack(): void {
    this.#isWhole = false
    if (this.#cells.length === 0) return
    for (const [i, cell] of this.#cells.entries())
      this.#sheet.putCell(rowKey(this.#row), columnKey(this.#columns[i] ?? 0), cell)
    this.#forget()
  }
  end(): void {
    const row = rowKey(Math.max(this.#row, 1)),
      lent = this.#lender?.cellsIn(row)
    if (this.#isWhole && this.#cells.length === lent?.size && this.#sheet.cellsIn(row) === undefined) {
      if (this.#lender !== undefined) this.#sheet.borrowRow(row, this.#lender)
      this.#forget()
    } else this.putBack()
  }
  #forget(): void {
    this.#cells.length = 0
    this.#columns.length = 0
  }
}
