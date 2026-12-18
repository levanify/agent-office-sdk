import type { MarginReader } from '@office/draw'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

export interface Instead { readonly parts: (sheet: SheetReader) => SheetReader['parts']; readonly margin?: MarginReader }
export function seenWith(book: WorkbookReader, { parts, margin = book.margin }: Instead): WorkbookReader {
  const sheets = book.sheets.map((sheet): SheetReader => ({
    id: sheet.id, name: sheet.name, visibility: sheet.visibility, rows: sheet.rows, columns: sheet.columns, rowSizes: sheet.rowSizes, columnSizes: sheet.columnSizes, part: sheet.part, cell: sheet.cell, cellsIn: sheet.cellsIn, filledRows: sheet.filledRows, used: sheet.used, parts: parts(sheet),
  }))
  return {
    kind: 'sheet', title: book.title, sheets, sheet: (id) => sheets.find((s) => s.id === id), sheetNamed: book.sheetNamed, styles: book.styles, style: book.style, names: book.names, calculation: book.calculation, outside: book.outside, theme: book.theme, unknownParts: book.unknownParts, keptPart: book.keptPart, keptPaths: book.keptPaths,
    changedHere: book.changedHere, calculator: book.calculator, originalDoubt: book.originalDoubt, seen: undefined, overlaps: book.overlaps, anchorFor: book.anchorFor, addressOf: book.addressOf, margin,
  }
}
