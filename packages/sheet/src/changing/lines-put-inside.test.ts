import { describe, expect, it } from 'vitest'
import { bothClash, made, unlikeOrders, type Asked } from './trying-edits.ts'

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
