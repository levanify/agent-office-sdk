import { refuse } from '@office/core'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'

const replay = {
  edit: 'recordOperations',
  action: 'replay',
  steps: [
    { edit: 'setStyle', range: 'A1:B1', font: { bold: true } },
    { edit: 'setStyle', range: 'B2:B4', numberFormat: '0.00' },
  ],
  parameters: { target: 'Plan!B2' },
}
const start = () => calculated(writtenWorkbook({ sheets: { Plan: { B2: 1, C3: 2, C4: 3, C5: 4 } } }))
it('S07 detects conflicting formats in a later recorded step without reserving untouched gaps [cap:SH-82] [cap:CMD-SPREADSHEET-RECORD-OPERATIONS]', () => {
  const book = start(),
    record = done(openSheet(book).request([replay], contextOf(), atNine))
  for (const cell of ['C5', 'B4']) {
    const other = openSheet(book)
    const change = done(
      other.request(
        [{ edit: 'setStyle', range: 'Plan!' + cell, font: { italic: true } }],
        contextOf('u_2', 'b'),
        atNine,
      ),
    )
    const seen = other.save()
    const result = other.accept(record.edits, atNine, {
      allow: (touches) =>
        other.clashes(touches, change.touched) ? refuse('changed_since', 'Review the changed format') : undefined,
    })
    expect('refusal' in result ? result.refusal.refused : 'ok').toBe(cell === 'C5' ? 'changed_since' : 'ok')
    if (cell === 'C5') expect(other.save()).toEqual(seen)
  }
})
it('S07 refuses stale recorded destinations on expansion, deletion or newly active protection [cap:SH-82] [cap:CMD-SPREADSHEET-RECORD-OPERATIONS]', () => {
  const book = start(),
    record = done(openSheet(book).request([replay], contextOf(), atNine))
  for (const [edit, reason] of [
    [{ edit: 'insertRows', before: 'Plan!4', count: 1 }, 'deleted'],
    [{ edit: 'deleteRows', rows: 'Plan!4:4' }, 'deleted'],
    [{ edit: 'protectSheet', sheet: 'Plan', on: true }, 'not_allowed'],
  ] as const) {
    const other = openSheet(book)
    done(other.request([edit], contextOf('u_2', 'b'), atNine))
    const seen = other.save()
    expect(other.accept(record.edits, atNine)).toMatchObject({ refusal: { refused: reason } })
    expect(other.save()).toEqual(seen)
  }
})
