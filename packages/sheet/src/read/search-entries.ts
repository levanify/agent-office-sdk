import { addAll } from '../model/extremes.ts'
import { shownValue, type Cell } from '../model/cell.ts'
import { placeOfRows } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { boxName } from './places.ts'

export interface Entry {
  readonly place: string
  readonly shownAt: string
  readonly title: string
  readonly text: string
  readonly role: 'viewer' | 'commenter' | 'editor'
}
const longest = 4_000
function searchable(cell: Cell): string | number | undefined {
  const value = shownValue(cell)
  return (typeof value === 'string' && value.trim() !== '') ||
    (typeof value === 'number' && cell.formula === undefined && cell.spilledFrom === undefined)
    ? value
    : undefined
}
function hasWords(line: ReadonlyMap<unknown, Cell>): boolean {
  for (const cell of line.values()) if (typeof searchable(cell) === 'string') return true
  return false
}
export function searchEntries(book: WorkbookReader): readonly Entry[] {
  const found: Entry[] = []
  for (const sheet of book.sheets) {
    const rows: { readonly at: number; readonly entry: Entry }[] = []
    for (const [row, line] of sheet.filledRows) {
      if (!hasWords(line)) continue
      const at = sheet.rows.positionOf(row),
        words = [...line]
          .flatMap(([column, cell]) => {
            const value = searchable(cell)
            return value === undefined ? [] : [{ column: sheet.columns.positionOf(column) ?? 0, value }]
          })
          .sort((a, b) => a.column - b.column)
      const [first] = words,
        last = words.at(-1)
      if (at === undefined || first === undefined || last === undefined) continue
      const box = { fromRow: at, toRow: at, fromColumn: first.column, toColumn: last.column }
      rows.push({
        at,
        entry: {
          place: placeOfRows(sheet.id, row),
          shownAt: boxName({ sheet, box, whole: 'cells' }),
          title: sheet.name,
          text: words
            .map((w) => w.value)
            .join(' | ')
            .slice(0, longest),
          role: 'viewer',
        },
      })
    }
    addAll(found, [
      {
        place: sheet.id,
        shownAt: boxName({ sheet, box: { fromRow: 1, toRow: 1, fromColumn: 1, toColumn: 1 }, whole: 'sheet' }),
        title: sheet.name,
        text: [sheet.name, ...sheet.parts.tables.map((t) => t.name)].join(' | '),
        role: 'viewer',
      },
      ...rows.sort((a, b) => a.at - b.at).map((r) => r.entry),
    ])
    for (const note of sheet.parts.notes) {
      const row = sheet.rows.positionOf(note.row),
        column = sheet.columns.positionOf(note.column)
      if (row !== undefined && column !== undefined)
        found.push({
          place: `${sheet.id}/note/${note.row}/${note.column}`,
          shownAt: boxName({
            sheet,
            box: { fromRow: row, toRow: row, fromColumn: column, toColumn: column },
            whole: 'cells',
          }),
          title: sheet.name,
          text: note.text.slice(0, longest),
          role: 'editor',
        })
    }
  }
  for (const c of book.margin.comments)
    found.push({
      place: c.id,
      shownAt: book.addressOf(c.at) ?? '',
      title: 'Comment',
      text: [c.text, ...c.replies.map((r) => r.text)].join(' | ').slice(0, longest),
      role: 'commenter',
    })
  return found
}
