import { mostCellsRead, mostCharactersRead } from './most-read.data.ts'
import { refuse } from '@office/core'
import { shownValue, type Cell } from '../model/cell.ts'
import { pivotsOn } from '../model/pivot-status.ts'
import { unusableName } from '../model/sheet-name.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { whatLeaves, type Copy } from './what-leaves.ts'
export interface Positioned {
  readonly row: number
  readonly column: number
  readonly cell: Cell
}
export function binarySelection(book: WorkbookReader, copy: Copy, place: string | undefined, format: 'XLS' | 'XLSB') {
  if (copy === 'refresh') return refuse('invalid', `An ${format} file cannot be a copy to refresh`)
  const selected = place === undefined ? undefined : book.sheetNamed(place)
  if (place !== undefined && selected === undefined)
    return refuse('invalid', `Choose a worksheet by name or omit place for the whole ${format} file`)
  const sheets = selected === undefined ? book.sheets : [selected]

  if (sheets.length === 0 || sheets.length > 256)
    return refuse('too_large', `An ${format} file takes between 1 and 256 worksheets`)
  if (
    book.structure !== undefined ||
    book.sheets.some(
      (sheet) =>
        sheet.parts.protection !== null ||
        (sheet.parts.rangePolicies?.length ?? 0) > 0 ||
        sheet.visibility !== 'visible' ||
        [...sheet.rowSizes.values(), ...sheet.columnSizes.values()].some((size) => size.hidden),
    )
  )
    return refuse('unsupported', `${format} conversion cannot preserve hidden data or access protections`)
  const named = unusableName(sheets)
  if (named !== undefined) return refuse('unsupported', named)
  const styles = new Set<number>()
  const tabs: Positioned[][] = []
  let left = mostCellsRead,
    characters = mostCharactersRead
  for (const sheet of sheets) {
    const cells: Positioned[] = []
    for (const [rk, rowCells] of sheet.filledRows) {
      const row = sheet.rows.positionOf(rk)
      if (row === undefined) continue
      if (format === 'XLS' && row > 65536) return refuse('too_large', 'XLS supports at most 65,536 rows')
      for (const [ck, cell] of rowCells) {
        const column = sheet.columns.positionOf(ck)
        if (column === undefined) continue
        if (format === 'XLS' && column > 256) return refuse('too_large', 'XLS supports at most 256 columns')
        styles.add(cell.style)
        if (styles.size > 4000) return refuse('too_large', `${format} supports at most 4,000 used cell styles`)
        const value = shownValue(cell)
        if (typeof value === 'string') {
          if (value.length > 32767) return refuse('too_large', `${format} supports at most 32,767 characters per cell`)
          characters -= value.length
        }
        if (--left < 0 || characters < 0)
          return refuse('too_large', `The workbook exceeds the ${format} conversion limit`)
        cells.push({ row, column, cell })
      }
    }
    tabs.push(cells.sort((a, b) => (a.row === b.row ? a.column - b.column : a.row - b.row)))
  }
  const leaving = whatLeaves(book, copy)
  if (
    leaving.notCurrent.length > 0 ||
    book.sheets.some((sheet) => pivotsOn(book, sheet).some((p) => p.state !== 'current'))
  )
    return refuse('unconfirmed', `Refresh out-of-date values before exporting ${format}`)
  return { tabs, sheets, leaving }
}
