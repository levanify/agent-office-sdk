import type { MarginReader } from '@office/draw'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

export type Instead = { readonly parts: (sheet: SheetReader) => SheetReader['parts']; readonly margin?: MarginReader } | { readonly sheet: (sheet: SheetReader) => SheetReader }
export function seenWith(book: WorkbookReader, instead: Instead): WorkbookReader {
  const margin = 'margin' in instead ? instead.margin ?? book.margin : book.margin, sheets = book.sheets.map('sheet' in instead ? instead.sheet : (sheet): SheetReader => ({
    id: sheet.id, name: sheet.name, visibility: sheet.visibility, rows: sheet.rows, columns: sheet.columns, rowSizes: sheet.rowSizes, columnSizes: sheet.columnSizes, part: sheet.part, cell: sheet.cell, cellsIn: sheet.cellsIn, filledRows: sheet.filledRows, used: sheet.used, parts: instead.parts(sheet),
  }))
  const withId = (id: SheetReader['id']): SheetReader | undefined => sheets.find((s) => s.id === id)
  return {
    kind: 'sheet', title: book.title, sheets, sheet: withId, sheetNamed: (name) => { const its = book.sheetNamed(name); return its === undefined ? undefined : withId(its.id) }, styles: book.styles, style: book.style, names: book.names, calculation: book.calculation, outside: book.outside, theme: book.theme, unknownParts: book.unknownParts, keptPart: book.keptPart, keptPaths: book.keptPaths,
    changedHere: book.changedHere, calculator: book.calculator, originalDoubt: book.originalDoubt, seen: undefined, overlaps: book.overlaps, anchorFor: book.anchorFor, addressOf: book.addressOf, margin,
  }
}
