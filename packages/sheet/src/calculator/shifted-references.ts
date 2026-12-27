import type { FormulaShape } from '../model/formula-shape.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { Spot } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { boxOfReference } from './formula-reference.ts'

const missing: readonly number[] = [0x7fff_ffff, 0x7fff_ffff],
  corners = [
    ['fromRow', 'row'],
    ['fromColumn', 'column'],
    ['toRow', 'row'],
    ['toColumn', 'column'],
  ] as const
export class ShiftedReferences {
  readonly #cells: Cells
  readonly isNeeded: boolean
  constructor(book: WorkbookReader, cells: Cells) {
    this.#cells = cells
    this.isNeeded = book.sheets.some(({ rows, columns }) => !rows.untouched || !columns.untouched)
  }
  readonly of = (shape: FormulaShape, at: Spot): readonly number[] => {
    const found: number[] = []
    for (let i = 0; i < shape.references; i++) {
      const cell = shape.cellAt(i)
      for (const n of cell >= 0 ? this.#cell(shape, cell, at) : this.#area(shape, i, at)) found.push(n)
    }
    return found
  }
  #cell(shape: FormulaShape, cell: number, at: Spot): readonly number[] {
    const named = shape.sheetFrom(cell),
      number = named === undefined ? at.sheet : this.#cells.numberOf(named),
      sheet = number === undefined ? undefined : this.#cells.sheet(number),
      row = sheet?.rows.positionOf(shape.rowFrom(cell, at.rowKey)),
      column = sheet?.columns.positionOf(shape.columnFrom(cell, at.columnKey)),
      { row: isRowFixed, column: isColumnFixed } = shape.fixedFrom(cell)
    if (row === undefined || column === undefined) return missing
    return [isRowFixed ? row : row - at.row, isColumnFixed ? column : column - at.column]
  }
  #area(shape: FormulaShape, place: number, at: Spot): readonly number[] {
    const reference = shape.referenceAt(place, at.rowKey, at.columnKey),
      number = reference?.sheet === undefined ? at.sheet : this.#cells.numberOf(reference.sheet),
      sheet = number === undefined ? undefined : this.#cells.sheet(number),
      box = sheet === undefined || reference === undefined ? undefined : boxOfReference(sheet, reference)
    if (box === undefined || reference === undefined) return missing
    return corners.map(([corner, line]) => (reference.fixed[corner] ? box[corner] : box[corner] - at[line]))
  }
}
