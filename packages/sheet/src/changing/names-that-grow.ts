import { loadFormula } from '../calculator/formula-text.ts'
import { spillsIn } from '../calculator/formula-shape.ts'
import type { Naming } from '../calculator/named-in.ts'
import type { SheetParts } from '../model/sheet-parts.ts'
import type { Cell, Formula } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { DefinedName, WorkbookReader } from '../model/workbook.ts'
import type { Recording } from './recording.ts'
import type { Coming } from './touching.ts'

interface Grown { readonly sheet: SheetId; readonly row: RowKey; readonly column: ColumnKey; readonly cell: Cell; readonly formula: Formula }
const says = (formula: Formula, names: ReadonlySet<string>): boolean => formula.parts.some((part) => typeof part === 'string' && [...names].some((name) => part.toLowerCase().includes(name)))
function namesWith(changed: string, all: readonly DefinedName[]): ReadonlySet<string> {
  const found = new Set([changed.toLowerCase()])
  for (let before = 0; before < found.size;) {
    before = found.size
    for (const { name, means } of all) if (!found.has(name.toLowerCase()) && says(loadFormula(means), found)) found.add(name.toLowerCase())
  }
  return found
}
export const withTables = (book: WorkbookReader, on: SheetId, tables: SheetParts['tables']): Naming => ({ names: book.names, sheets: book.sheets.map(({ id, name, parts }) => ({ id, name, parts: id === on ? { tables } : parts })) })
export function spillingNow(book: WorkbookReader, changed: string, names: readonly DefinedName[]): readonly Grown[] { return growing(book, changed, { names, sheets: book.sheets }) }
export function growing(book: WorkbookReader, changed: string, next: Naming): readonly Grown[] {
  const words = namesWith(changed, [...book.names, ...next.names])
  return book.sheets.flatMap((sheet) => [...sheet.filledRows].flatMap(([row, line]) => [...line].flatMap(([column, cell]): readonly Grown[] => {
    const { formula } = cell
    if (formula?.kind !== 'plain' || !says(formula, words) || spillsIn(formula, book, sheet) || !spillsIn(formula, next, sheet)) return []
    return [{ sheet: sheet.id, row, column, cell, formula: { ...formula, kind: 'dynamic' } }]
  })))
}
export const comingOf = (grown: readonly Grown[]): ReadonlyMap<SheetId, readonly Coming[]> => {
  const found = new Map<SheetId, Coming[]>()
  for (const { sheet, row, column, formula } of grown) { const list = found.get(sheet) ?? []; found.set(sheet, list); list.push({ row, column, typed: null, formula }) }
  return found
}
export function putNames(to: Recording, changed: string, names: readonly DefinedName[]): void {
  const grown = spillingNow(to.book, changed, names)
  to.names(names)
  putGrown(to, grown)
}
export function putGrown(to: Recording, grown: readonly Grown[]): void {
  for (const { sheet, row, column, cell, formula } of grown) to.content(sheet, row, column, { ...cell, formula })
}
