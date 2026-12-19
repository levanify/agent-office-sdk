import { expect, it } from 'vitest'
import type { OpenSheet } from './on-the-rich-workbook.ts'
import { bothClash, doing, made, unlikeOrders, type Asked } from './trying-edits.ts'

const start = (): OpenSheet => doing(made({ List: { A1: 'Name', B1: 'Amount', A2: 'a', B2: 1, A3: 'b', B3: 2, A4: 'c', B4: 3, G1: 'Group', H1: 'Sum', G2: 5, H2: 50, G3: 1, H3: 60 } }),
  { edit: 'setFilter', range: 'List!A1:B4', columns: [{ column: 'Amount', conditions: [{ is: 'greaterThan', value: 1 }] }] }, { edit: 'setTable', name: 'Flags', range: 'List!G1:H3' }, { edit: 'setFilter', range: 'Flags', columns: [{ column: 'Group', conditions: [{ is: 'lessThan', value: 5 }] }] })
const amount = (value: number): Asked => ({ edit: 'setCells', at: 'List!B2', values: [[value]] }), name: Asked = { edit: 'setCells', at: 'List!A2', values: [['z']] }
it.each<readonly [string, Asked]>([
  ['is cleared', { edit: 'setFilter', range: 'Flags', columns: [] }], ['is taken away', { edit: 'setFilter', range: 'Flags', columns: null }], ['goes with its table', { edit: 'removeTable', table: 'Flags' }], ['is switched off', { edit: 'setTable', table: 'Flags', filter: false }],
])('E03 S06 ask each other when a filter %s and a number changes that decides whether another filter still hides the row', (_how, edit) => {
  expect([bothClash(start(), edit, amount(9)), bothClash(start(), edit, name)]).toEqual([[true, true], [false, false]])
})

const free = (): OpenSheet => doing(made({ List: { G1: 'Group', H1: 'Sum', G2: 5, H2: 50, G3: 1, H3: 60 } }), { edit: 'setTable', name: 'Flags', range: 'List!G1:H3' }, { edit: 'setFilter', range: 'Flags', columns: null }), filtered: Asked = { edit: 'setFilter', range: 'Flags', columns: [{ column: 'Group', conditions: [{ is: 'greaterThan', value: 0 }] }] }
it('E03 S06 a table that somebody changes keeps the filter that somebody else sets meanwhile', () => {
  const changes: readonly Asked[] = [{ edit: 'setTable', table: 'Flags', style: 'TableStyleLight1' }, { edit: 'setTable', table: 'Flags', range: 'List!G1:H3' }, { edit: 'setTable', table: 'Flags', range: 'List!G1:H2' }, { edit: 'setTable', table: 'Flags', filter: false }, { edit: 'setTable', table: 'Flags', filter: true }, { edit: 'setTable', table: 'Flags', totals: { Sum: 'sum' } }]
  expect(unlikeOrders(free(), changes, [filtered])).toEqual([])
  expect(changes.map((change) => bothClash(free(), change, filtered)[0])).toEqual([false, false, true, true, true, false])
})
