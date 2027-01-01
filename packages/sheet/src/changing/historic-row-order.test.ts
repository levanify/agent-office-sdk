import { Schema } from 'effect'
import { Recorded } from '@office/core'
import { expect, it } from 'vitest'
import { openSheet, shown, type OpenSheet } from './on-the-rich-workbook.ts'
import { doing, made } from './trying-edits.ts'
const sheet = 'w_1'
const ids = [{ first: 2, count: 1 }]
const replay = (file: OpenSheet, edit: string, recorded: unknown): void => {
  file.replay(
    Schema.decodeUnknownSync(Recorded)({ edits: [{ edit, version: 1, recorded }], touched: [], undo: [], moved: 0 }),
  )
}
it('E17 S12 replays the original unsplit partial hyperlink and the recorded permutation on a previous sort [cap:SH-19] [cap:CMD-SPREADSHEET-SORT]', () => {
  const link = { edit: 'setHyperlink', at: 'S!A2:B2', to: 'https://example.org/offer' }
  const file = doing(made({ S: { A1: 'Outside', B1: 'Rank', A2: 'First', B2: 2, A3: 'Second', B3: 1 } }), link)
  const fresh = openSheet(file.save())
  const area = { fromRow: 2, toRow: 3, fromColumn: 2, toColumn: 2 }
  const initial = file.reader.sheets[0]?.parts.links
  expect(initial).toHaveLength(1)
  replay(file, 'sort', { sheet, area, order: [{ first: 3, count: 1 }, ...ids], by: [{ column: 2, down: false }] })
  expect(shown(file, 'S!B2 S!B3')).toEqual([1, 2])
  expect(file.reader.sheets[0]?.parts.links).toEqual(initial)
  doing(fresh, { edit: 'sort', range: 'S!B1:B3', by: [{ column: 'Rank' }] })
  expect(shown(fresh, 'S!B2 S!B3')).toEqual([1, 2])
  expect(fresh.reader.sheets[0]?.parts.links).toHaveLength(2)
})
it('E17 S13 replays recorded filter and hidden rows before independent manual reasons were recorded [cap:SH-20] [cap:CMD-SPREADSHEET-SET-HIDDEN] [cap:CMD-SPREADSHEET-SET-FILTER]', () => {
  const file = doing(made({ S: { A1: 'Rank', A2: 1, A3: 3 } }), { edit: 'setHidden', rows: 'S!2:2', hidden: true })
  const area = { fromRow: 1, toRow: 3, fromColumn: 1, toColumn: 1 }
  replay(file, 'setFilter', {
    sheet,
    area,
    hide: ids,
    show: [],
    filter: { area, columns: [{ column: 1, values: ['3'] }] },
  })
  expect([...(file.reader.sheets[0]?.rowSizes.values() ?? [])]).toEqual([
    { hidden: true, filtered: true, level: 0, folded: false },
  ])
  replay(file, 'setHidden', { sheet, rows: ids, hidden: false })
  expect(file.reader.sheets[0]?.rowSizes.size).toBe(0)
})
