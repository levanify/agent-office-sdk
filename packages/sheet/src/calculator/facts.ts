import { Result } from 'effect'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { BesideCells } from '../model/beside-cells.ts'
import type { CellStyle } from '../model/style.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { CellFacts } from '../values/desk.ts'
import { writeFormula } from './formula-text.ts'
import { reading } from './formula-tokens.ts'
import { tokensOf } from './formula-tree.ts'

const total = /^(?:.*[^A-Z0-9_.])?(?:SUBTOTAL|AGGREGATE)(?![A-Z0-9_.])/is
export function factsOf(
  book: WorkbookReader,
  sheet: SheetReader,
  row: number,
  column: number,
  ask: (kind: BesideCells) => void,
): CellFacts {
  const rowKey = sheet.rows.keyAt(row),
    columnKey = sheet.columns.keyAt(column),
    cell = rowKey === undefined || columnKey === undefined ? undefined : sheet.cell(rowKey, columnKey),
    formula = cell?.formula
  const look = (): CellStyle => {
    ask('looks')
    return book.style(
      cell?.style ?? (rowKey === undefined || columnKey === undefined ? 0 : inheritedStyle(sheet, rowKey, columnKey)),
    )
  }
  return {
    isFormula: formula !== undefined,
    get formulaText() {
      ask('names')
      if (formula === undefined || (sheet.parts.protection !== null && look().hidden)) return undefined
      return Result.getOrUndefined(
        reading(() => {
          if (
            tokensOf(formula).some(
              (part) => (part.kind === 'spot' || part.kind === 'word') && part.sheet?.book !== undefined,
            )
          )
            return undefined
          const text = '=' + writeFormula(formula, { book, sheet, row, column })
          return text.length <= 8192 ? text : undefined
        }),
      )
    },
    get isTotal() {
      return (
        formula?.parts.some((p) => typeof p === 'string' && total.test(p)) === true &&
        tokensOf(formula).some((t) => t.kind === 'word' && t.called && total.test(t.text))
      )
    },
    get rowHidden() {
      ask('rows shown')
      const size = rowKey === undefined ? undefined : sheet.rowSizes.get(rowKey)
      return size?.hidden !== true ? 'no' : size.filtered === true ? 'by a filter' : 'by hand'
    },
    get format() {
      return look().numberFormat
    },
    get locked() {
      return look().locked
    },
    get columnWidth() {
      ask('widths')
      const size = columnKey === undefined ? undefined : sheet.columnSizes.get(columnKey)
      return size?.hidden === true ? 0 : (size?.size ?? sheet.parts.standardWidth)
    },
  }
}
