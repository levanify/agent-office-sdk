import { describe, expect, it } from 'vitest'
import type { OpenSheet } from './on-the-rich-workbook.ts'
import { bothClash, doing, made, unlikeOrders, type Asked } from './trying-edits.ts'

const cells = { S: Object.fromEntries(['A', 'B', 'C', 'D', 'E'].flatMap((c, i) => [1, 2, 3, 4, 5, 6].map((r) => [`${c}${r}`, r === 1 ? `H${c}` : (i + 2) * r]))) }
const insides: readonly Asked[] = ['S!3', 'S!4'].flatMap((before): Asked[] => [{ edit: 'insertRows', before, values: [[101, 102, 103, 104, 105]] }]).concat(['S!B', 'S!C'].map((before) => ({ edit: 'insertColumns', before, values: [[201], [202], [203], [204], [205], [206]] })))
const on = ['S!A2:C4', 'S!B2:D5', 'S!A1:E6']
const areas: readonly Asked[] = on.flatMap((range): Asked[] => [...['content', 'notes', 'hyperlinks', 'everything'].map((what) => ({ edit: 'clearCells', range, what })), { edit: 'sort', range, headings: false, by: [{ column: 'B', descending: true }] }, { edit: 'sort', range, headings: true, by: [{ column: 'B', descending: true }] }, { edit: 'fillCells', range, direction: 'down' }, { edit: 'fillCells', range, direction: 'right' }, { edit: 'copyCells', from: range, to: 'S!A9' }, { edit: 'copyCells', from: 'S!A1:B2', to: range }, { edit: 'moveCells', from: range, to: 'S!A9' }, { edit: 'moveCells', from: range, to: 'S!B3' }, { edit: 'deleteCells', range, shift: 'up' }, { edit: 'deleteCells', range, shift: 'left' }, { edit: 'insertCells', range, shift: 'down' }, { edit: 'insertCells', range, shift: 'right' }, { edit: 'replaceText', find: '0', with: '7', range }, { edit: 'setHyperlink', at: range, to: 'https://example.com/' }, { edit: 'setTable', range, name: 'T' }, { edit: 'setFilter', range, columns: [{ column: 'B', values: ['6'] }] }, { edit: 'mergeCells', range }, { edit: 'setSensitivityTable', range, columnInput: 'S!H1' }, { edit: 'removeDuplicates', range }, { edit: 'splitText', range, by: ',' }, { edit: 'transpose', range }, { edit: 'setReferences', range, fixed: 'both' }])

describe('lines put in the middle of cells that somebody else changes', () => {
  it('E01 both notice it, or both orders end in the same file', () => { expect(unlikeOrders(made(cells), areas, insides)).toEqual([]) })
  it('E01 new numbers are never cleared together with the cells around them', () => {
    const clears = { edit: 'clearCells', range: 'S!B2:C4', what: 'content' }
    expect(bothClash(made(cells), clears, { edit: 'insertRows', before: 'S!3', values: [[1, 2, 3]] })).toEqual([true, true])
    expect(bothClash(made(cells), clears, { edit: 'insertRows', before: 'S!6', values: [[1, 2, 3]] })).toEqual([false, false])
  })
})

describe('a line of numbers put between the rows of a table while somebody types beside it', () => {
  const start = (): OpenSheet => doing(made({ S: { C7: 'One', D7: 'Two', C8: 1, D8: 2, C9: 3, D9: 4 } }), { edit: 'setTable', range: 'S!C7:D9', name: 'Deals' }), heading: Asked = { edit: 'setCells', at: 'S!E7', values: [['Three']] }
  it.each<readonly [string, Asked, Asked]>([
    ['a row, and a new heading', { edit: 'insertRows', before: 'S!8', values: [[null, null, null, null, 86]] }, heading], ['a column, and a new row', { edit: 'insertColumns', before: 'S!D', values: [...Array.from({ length: 9 }, () => [null]), [86]] }, { edit: 'setCells', at: 'S!C10', values: [[5]] }],
  ])('E03 T04 asks, because the table may or may not grow: %s', (_what, inside, beside) => {
    expect([bothClash(start(), inside, beside), bothClash(start(), inside, { edit: 'setCells', at: 'S!H2', values: [[5]] })]).toEqual([[true, true], [false, false]])
  })
})
describe('cells that are merged or split while somebody copies them', () => {
  const start = (): OpenSheet => doing(made({ S: { A1: 'One', C1: 'Two' } }), { edit: 'mergeCells', range: 'S!A1:B1', how: 'merge' }), copy = (from: string, what: string): Asked => ({ edit: 'copyCells', from, to: 'S!F7', what })
  it('E03 S08 asks when the merged cells come along, and not when only the numbers do', () => {
    const split: Asked = { edit: 'mergeCells', range: 'S!A1:B1', how: 'split' }, merge: Asked = { edit: 'mergeCells', range: 'S!C1:D1', how: 'merge' }
    expect([bothClash(start(), split, copy('S!A1:B1', 'formats')), bothClash(start(), merge, copy('S!C1:D1', 'formats')), bothClash(start(), split, copy('S!A1:B1', 'values'))]).toEqual([[true, true], [true, true], [false, false]])
  })
})
