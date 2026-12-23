import { writeFormula } from '../calculator/formula-text.ts'
import type { Cell } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

interface Written {
  readonly text: string
  readonly cell: Cell
}
export const hidesFormula = (book: WorkbookReader, sheet: SheetReader, cell: Cell): boolean =>
  sheet.parts.protection !== null && book.style(cell.style).hidden
export class ShownFormulas {
  readonly #book: WorkbookReader
  readonly #sheet: SheetReader
  readonly #kept = new WeakMap<Cell, Written>()
  constructor(book: WorkbookReader, sheet: SheetReader) {
    this.#book = book
    this.#sheet = sheet
  }
  readonly textAt = (cell: Cell | undefined, row: number, column: number): string | undefined => {
    if (cell?.formula === undefined || !this.#sheet.parts.view.formulas) return undefined
    if (hidesFormula(this.#book, this.#sheet, cell)) return undefined
    const text = writeFormula(cell.formula, { book: this.#book, sheet: this.#sheet, row, column })
    return text.startsWith('=') ? text : '=' + text
  }
  readonly inPlace = (cell: Cell, row: number, column: number): Cell => {
    const text = this.textAt(cell, row, column)
    if (text === undefined) return cell
    const known = this.#kept.get(cell)
    if (known?.text === text) return known.cell
    const written = { ...cell, typed: text, rich: undefined, formula: undefined, result: undefined }
    this.#kept.set(cell, { text, cell: written })
    return written
  }
}
