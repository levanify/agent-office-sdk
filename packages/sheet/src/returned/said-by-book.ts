import type { WorkbookReader } from '../model/workbook.ts'
import { formulaText } from '../file/read-formulas.ts'
import { columnLetters } from '../model/address.ts'
import { isBlank } from './cells-that-differ.ts'

export function saidBy(book: WorkbookReader): ReadonlyMap<string, string> {
  const said = new Map<string, string>([['sheets', book.sheets.map((s) => `${s.name} ${s.visibility}`).join()]])
  for (const name of book.names) { const [sheet] = book.sheets; if (sheet !== undefined) said.set(`name ${name.name}`, 'stated') }
  for (const sheet of book.sheets) {
    for (const [rowKey, cells] of sheet.filledRows) for (const [columnKey, cell] of cells) {
      const row = sheet.rows.positionOf(rowKey), column = sheet.columns.positionOf(columnKey)
      if (row === undefined || column === undefined) continue
      const at = `${sheet.name}!${columnLetters(column)}${row}`, { font, fill, numberFormat } = book.style(cell.style)
      if (!isBlank(cell)) said.set(at, cell.formula === undefined ? JSON.stringify(cell.typed) : formulaText(cell.formula, { book, sheet, row, column }))
      if (!isBlank(cell)) said.set(`${at} look`, JSON.stringify([font.bold, font.italic, fill.pattern, numberFormat]))
    }
    const { merges, tables, notes, links, inputRules, formatRules, filter, drawings, sparklines } = sheet.parts
    said.set(`${sheet.name} parts`, JSON.stringify([merges.length, tables.map((t) => t.name), notes.map((n) => n.text).sort(), links.map((l) => l.to), inputRules.length, formatRules.length, filter === null, drawings.map((d) => d.name).sort(), sparklines.length]))
  }
  said.set('comments', JSON.stringify(book.margin.comments.map((c) => [c.text, c.open, c.replies.map((r) => r.text)]).sort((a, b) => (JSON.stringify(a) < JSON.stringify(b) ? -1 : 1))))
  return said
}
