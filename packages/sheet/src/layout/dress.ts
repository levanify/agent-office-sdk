import type { Cell } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { CellLook, CellLooks } from './cell-looks.ts'
import { displayRules, type Asker, type RuleLook } from './rules.ts'
import { TableLooks } from '../calculator/table-looks.ts'

export interface Dressed {
  readonly look: CellLook
  readonly rule: RuleLook | undefined
}
export class Dress {
  readonly rules: ReturnType<typeof displayRules>
  readonly #tables: TableLooks
  readonly #looks: CellLooks
  constructor(book: WorkbookReader, sheet: SheetReader, looks: CellLooks, ask: Asker) {
    this.#looks = looks
    this.rules = displayRules(book, sheet, looks, ask)
    this.#tables = new TableLooks(book, sheet)
  }
  readonly changed = (): void => {
    this.rules.changed()
    this.#tables.changed()
  }
  readonly notExact = (): readonly string[] => [...this.rules.doubts, ...this.#tables.notExact]
  readonly at = (row: number, column: number, cell: Cell | undefined): Dressed => {
    const style = this.#tables.dress(row, column, this.#looks.styleOf(row, column, cell)),
      rule = this.rules.at(row, column, cell, style)
    return { look: this.#looks.look(rule?.style ?? style), rule }
  }
}
