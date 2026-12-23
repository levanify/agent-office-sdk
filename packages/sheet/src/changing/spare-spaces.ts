import type { WorkbookReader } from '../model/workbook.ts'
import { filledIn, type Here } from './edit-parts.ts'
import { replaced, replacedRich } from './finding.ts'
import { lastingScalar } from './lasting.ts'
import type { Write } from './writes.ts'

function spareSpaces(text: string): readonly number[] {
  let end = text.length
  while (text.charAt(end - 1) === ' ') end--
  return Array.from(text.matchAll(/ /g), ({ index }) => index).filter(
    (at) => at === 0 || at >= end || text.charAt(at - 1) === ' ',
  )
}
export function withoutSpaces(book: WorkbookReader, { sheet, box }: Here): readonly Write[] {
  return [...filledIn(sheet, box)].flatMap(({ row, column }): readonly Write[] => {
    const cell = sheet.cell(row, column)
    if (cell === undefined || typeof cell.typed !== 'string') return []
    const spare = spareSpaces(cell.typed),
      text = replaced(cell.typed, spare, 1, '')
    if (spare.length === 0) return []
    if (text === '') return [{ row, column, content: {} }]
    const rich = cell.rich === undefined ? {} : { rich: replacedRich(cell.rich, spare, 1, '') },
      content = { typed: lastingScalar(text), ...rich }
    return [book.style(cell.style).quoted === true ? { row, column, content, look: 'text' } : { row, column, content }]
  })
}
