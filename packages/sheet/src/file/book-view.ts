import type { Drawing, SheetParts } from '../model/sheet-parts.ts'
import type { CellStyle } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

export const sheetWithParts = (sheet: SheetReader, parts: SheetParts): SheetReader => ({
  id: sheet.id,
  name: sheet.name,
  visibility: sheet.visibility,
  rows: sheet.rows,
  columns: sheet.columns,
  rowSizes: sheet.rowSizes,
  columnSizes: sheet.columnSizes,
  parts,
  part: sheet.part,
  cell: sheet.cell,
  cellsIn: sheet.cellsIn,
  filledRows: sheet.filledRows,
  get used() {
    return sheet.used
  },
})
export const sheetWithDrawings = (sheet: SheetReader, drawings: readonly Drawing[]): SheetReader =>
  sheetWithParts(sheet, { ...sheet.parts, drawings })
export function bookWithSheets(
  book: WorkbookReader,
  sheets: readonly SheetReader[],
  styles: readonly CellStyle[] = book.styles,
): WorkbookReader {
  const named = new Map(sheets.map((s) => [s.id, s])),
    {
      kind,
      title,
      names,
      structure,
      calculation,
      outside,
      theme,
      unknownParts,
      keptPart,
      keptPaths,
      changedHere,
      calculator,
      originalDoubt,
      seen,
      overlaps,
      margin,
      anchorFor,
      addressOf,
    } = book
  return {
    kind,
    title,
    names,
    structure,
    calculation,
    outside,
    theme,
    unknownParts,
    keptPart,
    keptPaths,
    changedHere,
    calculator,
    originalDoubt,
    seen,
    overlaps,
    margin,
    anchorFor,
    addressOf,
    sheets,
    styles,
    sheet: (id) => named.get(id),
    sheetNamed: (name) => {
      const wanted = name.toLowerCase()
      return sheets.find((s) => s.name.toLowerCase() === wanted)
    },
    style: (n) => styles[n] ?? book.style(n),
  }
}
