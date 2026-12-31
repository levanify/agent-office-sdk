import type { SettleContext } from '@office/core'
import { shownValue, type Cell, type Result, type Scalar } from '../model/cell.ts'
import { Workbook } from '../model/open-workbook.ts'
import { type Calculator, type MovedResult } from './calculate.ts'
import { startCalculating } from './start-calculating.ts'
import { writeCell, writtenWorkbook, type WrittenBook, type WrittenCell } from './written-workbook.ts'

export class WorkedWorkbook {
  readonly book: Workbook
  readonly calculator: Calculator
  readonly #sheet: string
  #now = '2026-12-19T10:30:00'
  constructor(written: WrittenBook | Workbook) {
    this.book = written instanceof Workbook ? written : writtenWorkbook(written)
    this.#sheet = this.book.sheets[0]?.name ?? ''
    this.calculator = startCalculating(this.book)
  }
  readonly settle = (fresh: SettleContext['fresh'] = 'no'): readonly MovedResult[] =>
    this.calculator.recalculate({ touched: this.book.takeTouched(), now: this.#now, fresh })
  readonly goTo = (now: string): void => {
    this.#now = now
  }
  readonly type = (cells: { readonly [address: string]: WrittenCell | undefined }): readonly MovedResult[] => {
    for (const [address, cell] of Object.entries(cells)) {
      const cut = address.indexOf('!')
      writeCell(this.book, cut < 0 ? this.#sheet : address.slice(0, cut), address.slice(cut + 1), cell)
    }
    return this.settle()
  }
  readonly cell = (address: string): Cell | undefined => {
    const found = this.book.find(address.includes('!') ? address : `'${this.#sheet}'!${address}`)
    if (found === undefined) throw new Error(`There is no ${address}`)
    return found.sheet.cell(found.area.fromRow, found.area.fromColumn)
  }
  readonly value = (address: string): string | number | boolean | null => plain(shownValue(this.cell(address)))
  readonly values = (...addresses: readonly string[]): readonly (string | number | boolean | null)[] =>
    addresses.map(this.value)
  readonly state = (address: string): Result['state'] | undefined => this.cell(address)?.result?.state
  readonly states = (...addresses: readonly string[]): readonly (Result['state'] | undefined)[] =>
    addresses.map(this.state)
}
const plain = (value: Scalar): string | number | boolean | null =>
  typeof value === 'object' && value !== null ? value.error : value
export function worked(
  cells: { readonly [address: string]: WrittenCell },
  more: Omit<WrittenBook, 'sheets'> = {},
): WorkedWorkbook {
  const made = new WorkedWorkbook({ sheets: { S: cells }, ...more })
  made.settle()
  return made
}
export const resultOfFormula = (
  formula: string,
  cells: { readonly [address: string]: WrittenCell } = {},
  at = 'Z51',
): string | number | boolean | null => worked({ ...cells, [at]: `=${formula}` }).value(at)
