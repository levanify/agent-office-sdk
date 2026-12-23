import { describe, expect, it } from 'vitest'
import type { OpenSheet } from './on-the-rich-workbook.ts'
import { doing, made, unlikeOrders, type Asked } from './trying-edits.ts'

const deals = (more: Readonly<Record<string, string | number>>): OpenSheet =>
  doing(made({ S: { A1: 'Price', B1: 'Qty', C1: 'Value', A2: 10, B2: 3, A3: 20, B3: 4, ...more }, Other: { A1: 1 } }), {
    edit: 'setTable',
    name: 'Deals',
    range: 'S!A1:C3',
  })
const typed = (at: string): readonly Asked[] => [
  { edit: 'setCells', at: `S!${at}`, values: [[7]] },
  { edit: 'setCells', at: `S!${at}`, values: [['=SEQUENCE(2)']] },
  { edit: 'setHyperlink', at: `S!${at}`, to: 'https://example.com/' },
  { edit: 'setCells', at: `S!${at}`, values: [['Qty']] },
]
const reshaping: readonly Asked[] = [
  { edit: 'setTable', table: 'Deals', range: 'S!A1:C4' },
  { edit: 'setTable', table: 'Deals', range: 'S!A1:D3' },
  { edit: 'setTable', table: 'Deals', range: 'S!A1:C2' },
  { edit: 'setTable', table: 'Deals', totals: { Qty: 'sum' } },
  { edit: 'setTable', table: 'Deals', name: 'Sales' },
  { edit: 'removeTable', table: 'Deals' },
  { edit: 'deleteRows', rows: 'S!4:4' },
  { edit: 'deleteRows', rows: 'S!3:4' },
  { edit: 'deleteColumns', columns: 'S!D:D' },
  { edit: 'deleteColumns', columns: 'S!C:D' },
  { edit: 'insertRows', before: 'S!4', count: 1 },
  { edit: 'insertRows', before: 'S!3', count: 1 },
  { edit: 'insertColumns', before: 'S!D', count: 1 },
  { edit: 'insertColumns', before: 'S!C', count: 1 },
  { edit: 'deleteCells', range: 'S!A4:C4', shift: 'up' },
  { edit: 'deleteCells', range: 'S!D1:D3', shift: 'left' },
  { edit: 'insertCells', range: 'S!A4:C4', shift: 'down' },
  { edit: 'insertCells', range: 'S!D1:D3', shift: 'right' },
  { edit: 'moveCells', from: 'S!A1:C3', to: 'S!B2' },
  { edit: 'moveCells', from: 'S!A5:B5', to: 'S!A6' },
  { edit: 'copyCells', from: 'Other!A1', to: 'S!A4' },
  { edit: 'clearCells', range: 'S!A4:D4' },
  { edit: 'clearCells', range: 'S!D1:D4' },
  { edit: 'insertCells', range: 'S!A1:C1', shift: 'down' },
  { edit: 'insertCells', range: 'S!A1:A3', shift: 'right' },
  { edit: 'moveCells', from: 'S!A1:C3', to: 'S!A2' },
  { edit: 'moveCells', from: 'S!E1:E3', to: 'S!D1' },
  {
    edit: 'setCells',
    at: 'S!A4',
    values: [
      [1, 2],
      [3, 4],
    ],
  },
  { edit: 'setCells', at: 'S!D1', values: [['Tax'], [2]] },
  { edit: 'setCells', at: 'S!D3', values: [[2]] },
  { edit: 'setCells', at: 'S!C4', values: [[2, 3]] },
  { edit: 'setCells', at: 'S!B1', values: [['Units']] },
  ...['S!D2', 'S!D3', 'S!A4', 'S!E5'].map((at) => ({ edit: 'setHyperlink', at, to: 'https://example.com/' })),
  ...['S!D2', 'S!B4'].map((at) => ({ edit: 'linkTo', at, artifact: 'a_1', address: 'Model!C12' })),
  { edit: 'insertRows', before: 'S!4', values: [[1, 2]] },
  { edit: 'insertColumns', before: 'S!D', values: [['Tax'], [2]] },
  { edit: 'setSensitivityTable', range: 'S!D3:E6', columnInput: 'S!A2' },
  { edit: 'sort', range: 'Deals', by: [{ column: 'Qty', descending: true }] },
]
const places = [1, 2, 3, 4, 5, 6].flatMap((row) => ['A', 'B', 'C', 'D', 'E'].map((column) => `${column}${row}`))
const starts: Readonly<Record<string, Readonly<Record<string, string | number>>>> = {
  'with nothing around it': {},
  'with a word under it': { B4: 'Sum' },
  'with a number beside it': { D2: 5 },
  'with cells one line away': { A5: 1, E1: 2 },
  'with a formula in a column': { C2: '=A2*B2', C3: '=A3*B3' },
}

describe('two people around a table', () => {
  for (const [says, more] of Object.entries(starts))
    it(`E03 both notice it, or both orders end in the same table, ${says}`, () => {
      expect(unlikeOrders(deals(more), reshaping, places.flatMap(typed))).toEqual([])
    })
  it('E03 both notice it, or both orders end in the same table, when one of them fills a column with formulas [cap:SH-30]', () => {
    const filling: readonly Asked[] = [
      { edit: 'setCells', at: 'S!C2', values: [['=A2*B2'], ['=A3*B3']] },
      { edit: 'copyCells', from: 'S!E2:E3', to: 'S!C2' },
    ]
    expect(unlikeOrders(deals({ E2: '=C2*2', E3: '=C3*2' }), reshaping, filling)).toEqual([])
  })
})
