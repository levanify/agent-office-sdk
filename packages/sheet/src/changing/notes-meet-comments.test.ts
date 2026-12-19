import { describe, expect, it } from 'vitest'
import { boxAt } from '../model/source-pieces.ts'
import type { OpenSheet } from './on-the-rich-workbook.ts'
import { atNine, contextOf, openSheet } from './on-the-rich-workbook.ts'
import { doing, made, unlikeOrders, type Asked } from './trying-edits.ts'

const start = (): OpenSheet => doing(made({ S: { A1: 'Name', B1: 'Sum', A2: 'b', B2: 1, A3: 'a', B3: 2, A4: 'c', B4: 3 }, Other: { A1: 1 } }), { edit: 'setNote', cell: 'S!A2', text: 'A note' }, { edit: 'setNote', cell: 'S!A3', text: 'Another' }, { edit: 'addComment', at: 'S!B3', text: 'Why?' }, { edit: 'addComment', at: 'S!D2', text: 'Who?' }, { edit: 'addComment', at: 'Other!B2', text: 'When?' })
function both(file: OpenSheet): readonly string[] {
  return file.reader.sheets.flatMap((sheet) => sheet.parts.notes.flatMap(({ row, column, text }) => {
    const down = sheet.rows.positionOf(row) ?? 0, across = sheet.columns.positionOf(column) ?? 0
    return file.reader.margin.comments.flatMap((c) => { const box = c.at.startsWith(`${sheet.id}/`) ? boxAt(sheet, c.at) : undefined; return box !== undefined && box.fromRow === down && box.fromColumn === across ? [`${text} and ${c.text}`] : [] })
  }))
}
const edits: readonly Asked[] = [
  { edit: 'setNote', cell: 'S!B3', text: 'New' }, { edit: 'addComment', at: 'S!A2', text: 'New' }, { edit: 'setNote', cell: 'S!C2', text: 'New' }, { edit: 'addComment', at: 'S!C2', text: 'New' },
  ...['S!B2', 'S!D2', 'S!C1', 'Other!A1', 'Other!B2'].flatMap((to) => ['S!A2', 'S!A1:A3', 'S!A1:B4'].flatMap((from) => [{ edit: 'copyCells', from, to, linksMayGo: true }, { edit: 'copyCells', from, to, what: 'values' }, { edit: 'moveCells', from, to, linksMayGo: true }])),
  ...['ascending', 'descending'].flatMap((way) => ['A', 'B'].map((column) => ({ edit: 'sort', range: 'S!A2:B4', headings: false, by: [{ column, descending: way === 'descending' }] }))),
  { edit: 'insertCells', range: 'S!A1', shift: 'right' }, { edit: 'insertCells', range: 'S!A2', shift: 'right' }, { edit: 'deleteCells', range: 'S!A1', shift: 'up' }, { edit: 'deleteCells', range: 'S!B2', shift: 'up' }, { edit: 'deleteCells', range: 'S!A3', shift: 'left' }, { edit: 'deleteRows', rows: 'S!2:2' }, { edit: 'deleteColumns', columns: 'S!A:A' }, { edit: 'copySheet', sheet: 'S', name: 'Copy' }, { edit: 'clearCells', range: 'S!A2:B3', what: 'everything' },
  { edit: 'mergeCells', range: 'S!A2:B3', how: 'merge', contentMayGo: true }, { edit: 'fillCells', range: 'S!A2:A4', direction: 'down' }, { edit: 'fillCells', range: 'S!A3:B3', direction: 'right' },
]

describe('a cell has either a note or a comment, as Excel keeps it', () => {
  it('S26 whatever is done to the cells', () => {
    const bytes = start().save(), found = edits.flatMap((edit) => { const file = openSheet(bytes), tried = file.request([edit], contextOf(), atNine); return 'refusal' in tried || both(file).length === 0 ? [] : [`${JSON.stringify(edit)}: ${both(file).join(', ')}`] })
    expect(found).toEqual([])
  })
  it('E03 whoever of two people is first', () => {
    expect(unlikeOrders(start(), edits, edits)).toEqual([])
  })
})
