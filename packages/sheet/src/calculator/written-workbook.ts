import { Schema } from 'effect'
import { Amount, UserText, isRefusal } from '@office/core'
import { Margin } from '@office/draw'
import type { Formula, Result, Scalar } from '../model/cell.ts'
import { SheetId } from '../model/ids.ts'
import { Workbook } from '../model/open-workbook.ts'
import { emptyParts } from '../model/sheet-parts.ts'
import { StyleTable, plainStyle } from '../model/style.ts'
import { Sheet, type Calculation } from '../model/workbook.ts'
import { readFormula, storeFormula } from './formula-text.ts'

export interface WrittenFormula {
  readonly formula: string
  readonly saved?: Scalar
  readonly kind?: Formula['kind']
  readonly area?: string
}
export type WrittenCell = Scalar | WrittenFormula
export interface WrittenBook {
  readonly sheets: { readonly [name: string]: { readonly [address: string]: WrittenCell } }
  readonly names?: { readonly [name: string]: string }
  readonly calculation?: Partial<Calculation>
}
const amount = (n: number): Amount => Schema.decodeUnknownSync(Amount)(n)

export function writtenWorkbook({ sheets, names = {}, calculation = {} }: WrittenBook): Workbook {
  const book = new Workbook({
    title: 'Book',
    styles: new StyleTable([plainStyle()]),
    names: [],
    outside: [],
    unknownParts: [],
    kept: new Map(),
    margin: new Margin(),
    changedHere: false,
    originalDoubt: undefined,
    sheets: Object.keys(sheets).map(
      (name, i) => new Sheet(Schema.decodeUnknownSync(SheetId)(`w_${i + 1}`), name, emptyParts()),
    ),
    theme: {
      colours: [],
      major: Schema.decodeUnknownSync(UserText)('Calibri'),
      minor: Schema.decodeUnknownSync(UserText)('Calibri'),
    },
    calculation: {
      mode: 'auto',
      loops: false,
      loopCount: amount(100),
      loopChange: amount(0.001),
      precisionAsShown: false,
      date1904: false,
      zone: Schema.decodeUnknownSync(UserText)('UTC'),
      random: amount(1),
      ...calculation,
    },
  })
  const [first] = book.sheets
  if (first === undefined) throw new Error('A workbook has at least one sheet')
  for (const [name, cells] of Object.entries(sheets))
    for (const [address, cell] of Object.entries(cells)) writeCell(book, name, address, cell)
  book.putNames(
    Object.entries(names).map(([name, text]) => ({
      name: Schema.decodeUnknownSync(UserText)(name),
      means: storeFormula(formulaFrom(text, book, first.name)),
      hidden: false,
    })),
  )
  return book
}
export function writeCell(book: Workbook, sheet: string, address: string, cell: WrittenCell | undefined): void {
  const found = book.find(`'${sheet}'!${address}`)
  if (found === undefined) throw new Error(`There is no ${sheet}!${address}`)
  const { fromRow: row, fromColumn: column } = found.area,
    empty = { typed: null, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined, style: 0 }
  const write = (
    next: Partial<{ readonly typed: Scalar; readonly formula: Formula; readonly result: Result }>,
  ): void => {
    book.putCell(found.sheet.id, row, column, { ...empty, ...next })
  }
  if (cell === undefined) book.putCell(found.sheet.id, row, column, undefined)
  else if (typeof cell === 'object' && cell !== null && 'formula' in cell) {
    const formula = formulaFrom(cell.formula, book, sheet, found.box.fromRow, found.box.fromColumn),
      area = cell.area === undefined ? undefined : book.find(`'${sheet}'!${cell.area}`)?.area
    write({
      formula: { ...formula, kind: cell.kind ?? formula.kind, area },
      ...(cell.saved === undefined ? {} : { result: { state: 'saved', value: cell.saved } }),
    })
    const inside =
      formula.kind === 'data_table' || cell.kind === 'data_table' || cell.kind === 'array'
        ? book.find(`'${sheet}'!${cell.area ?? address}`)?.box
        : undefined
    if (inside !== undefined && area !== undefined)
      for (let r = inside.fromRow; r <= inside.toRow; r++)
        for (let c = inside.fromColumn; c <= inside.toColumn; c++) {
          const down = found.sheet.rows.keyAt(r),
            right = found.sheet.columns.keyAt(c)
          if (down !== undefined && right !== undefined && (down !== row || right !== column))
            book.putCell(found.sheet.id, down, right, {
              ...empty,
              ...(cell.saved === undefined ? {} : { result: { state: 'saved', value: cell.saved } }),
              spilledFrom: { row, column },
            })
        }
  } else if (typeof cell === 'string' && cell.startsWith('='))
    write({ formula: formulaFrom(cell, book, sheet, found.box.fromRow, found.box.fromColumn) })
  else write({ typed: cell })
}
function formulaFrom(text: string, book: Workbook, sheet: string, row?: number, column?: number): Formula {
  const on = book.sheetNamed(sheet)
  if (on === undefined) throw new Error(`There is no sheet ${sheet}`)
  const formula = readFormula(text, {
    book,
    sheet: on,
    ...(row === undefined ? {} : { row }),
    ...(column === undefined ? {} : { column }),
  })
  if (isRefusal(formula)) throw new Error(`${text}: ${formula.message}`)
  return formula
}
