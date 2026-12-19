import { describe, expect, it } from 'vitest'
import type { OpenSheet } from './on-the-rich-workbook.ts'
import { bothClash, doing, made, unlikeOrders, type Asked } from './trying-edits.ts'

const letters = ['A', 'B', 'C', 'D', 'E', 'F'], totals = { A1: '=SUM(S!B3:D5)', A2: '=SUM(S!A2:F8)', A3: '=SUM(S!C4:C4)', A4: '=SUM(S!D:E)', A5: '=SUM(S!4:5)', A6: '=INDEX(S!B4:D5,1,1)' }
const start = (): OpenSheet => made({ S: Object.fromEntries(letters.flatMap((c, i) => [1, 2, 3, 4, 5, 6, 7, 8].map((r) => [`${c}${r}`, r === 1 ? `H${c}` : (i + 2) * r]))), T: totals })
const rows = [3, 4, 5, 6], columns = ['B', 'C', 'D', 'E'], ranges = [...rows.flatMap((r) => columns.map((c) => `S!${c}${r}`)), 'S!B3:D3', 'S!B5:D5', 'S!B4:D5', 'S!B3:B5', 'S!D3:D5', 'S!C3:D5', 'S!B3:D5', 'S!B5:D6', 'S!D3:E5']
const opened: readonly Asked[] = [...rows.map((r) => ({ edit: 'insertRows', before: `S!${r}`, count: 1 })), ...columns.map((c) => ({ edit: 'insertColumns', before: `S!${c}`, count: 1 }))]
const closed: readonly Asked[] = [...['3', '4', '5', '6', '3:4', '5:6'].map((at) => ({ edit: 'deleteRows', rows: `S!${at}` })), ...['B', 'C', 'D', 'E', 'D:E'].map((at) => ({ edit: 'deleteColumns', columns: `S!${at}` }))]
const shifted: readonly Asked[] = ranges.flatMap((range) => [...['up', 'left'].map((shift) => ({ edit: 'deleteCells', range, shift })), ...['down', 'right'].map((shift) => ({ edit: 'insertCells', range, shift }))])

describe('two changes that meet at the edge of a range', () => {
  it.each<readonly [string, readonly Asked[], readonly Asked[]]>([
    ['lines that come and lines that go', opened, closed], ['lines that come and cells that shift', opened, shifted], ['lines that go and cells that shift', closed, shifted], ['cells that shift, and others', shifted, shifted],
  ])('E01 F02 both notice it, or both orders end in the same file: %s', (_what, ones, others) => { expect(unlikeOrders(start(), ones, others)).toEqual([]) })
  it('E01 two people who delete lines beside each other are not asked', () => {
    const words = made({ S: Object.fromEntries([1, 2, 3, 4, 5, 6, 7, 8].map((r) => [`A${r}`, `word ${r}`])) })
    expect([bothClash(words, { edit: 'deleteRows', rows: 'S!4' }, { edit: 'deleteRows', rows: 'S!5' }), bothClash(words, { edit: 'deleteRows', rows: 'S!4' }, { edit: 'insertRows', before: 'S!7', count: 1 })]).toEqual([[false, false], [false, false]])
  })
})
describe('a piece taken out of a range that has a link or a rule, while somebody puts a line in at the cut', () => {
  const at = ['S!B3', 'S!C4', 'S!D5', 'S!B3:D3', 'S!B5:D5', 'S!B4:D4', 'S!B3:B5', 'S!D3:D5', 'S!C3:C5', 'S!A1:F3', 'S!A5:F7', 'S!A1:B7'], bare = (): OpenSheet => made({ S: Object.fromEntries(letters.flatMap((c, i) => [1, 2, 3, 4, 5, 6, 7].map((r) => [`${c}${r}`, r === 1 ? `H${c}` : (i + 2) * r]))) })
  const cuts: readonly Asked[] = at.flatMap((range): Asked[] => [
    ...['content', 'formats', 'hyperlinks', 'everything'].map((what) => ({ edit: 'clearCells', range, what })), ...['everything', 'formats', 'values'].map((what) => ({ edit: 'copyCells', from: 'S!F1:F1', to: range, what })), { edit: 'moveCells', from: range, to: 'S!J12' }, { edit: 'moveCells', from: 'S!J12:J12', to: range.split(':')[0] },
    { edit: 'setHyperlink', at: range, to: 'https://example.org/' }, { edit: 'setInputRule', range, rule: null }, { edit: 'setConditionalFormats', range, rules: null }, { edit: 'mergeCells', range, how: 'merge', contentMayGo: true }, ...['up', 'left'].map((shift) => ({ edit: 'deleteCells', range, shift })), ...['down', 'right'].map((shift) => ({ edit: 'insertCells', range, shift })),
  ])
  it.each<readonly [string, Asked]>([
    ['a link', { edit: 'setHyperlink', at: 'S!B3:D5', to: 'https://example.com/' }], ['an input rule', { edit: 'setInputRule', range: 'S!B3:D5', rule: { allow: 'wholeNumber', is: 'between', value: 0, and: 900 } }], ['a format rule', { edit: 'setConditionalFormats', range: 'S!B3:D5', rules: [{ when: 'value', is: 'greaterThan', value: 5, look: { fill: '#C6EFCE' } }] }],
  ])('E01 S14 S25 both notice it, or both orders end in the same file: %s', (_what, covered) => { expect(unlikeOrders(doing(bare(), covered), [...opened, ...closed], cuts)).toEqual([]) })
  it('E01 a line at the outer edge of the range, or beside a cut of other cells, is not asked about', () => {
    const linked = doing(bare(), { edit: 'setHyperlink', at: 'S!B3:D5', to: 'https://example.com/' }), clear = (range: string): Asked => ({ edit: 'clearCells', range, what: 'hyperlinks' }), row = (r: number): Asked => ({ edit: 'insertRows', before: `S!${r}`, count: 1 })
    expect([bothClash(linked, clear('S!B3:D3'), row(4)), bothClash(linked, clear('S!B3:D3'), row(3)), bothClash(linked, clear('S!B3:D3'), row(5)), bothClash(linked, clear('S!F3'), row(4))]).toEqual([[true, true], [false, false], [false, false], [false, false]])
  })
})
describe('two changes to the order of the sheets, or to a whole sheet', () => {
  const sheets = ['One', 'Two', 'Three', 'Four'], book = (across: boolean): OpenSheet => doing(made({ One: { A1: 1, A2: across ? '=SUM(Two:Three!A1)' : 7 }, Two: { A1: 2, B1: 3, A3: 'x' }, Three: { A1: 4 }, Four: { A1: 5 } }), { edit: 'mergeCells', range: 'Two!A3:B3', how: 'merge' })
  const places = [1, 2, 3, 4], order: readonly Asked[] = sheets.flatMap((sheet) => [{ edit: 'deleteSheet', sheet }, ...places.map((position) => ({ edit: 'moveSheet', sheet, position })), { edit: 'copySheet', sheet, name: `${sheet} again` }]), added: readonly Asked[] = places.map((position) => ({ edit: 'addSheet', name: `New ${position}`, position })), moved = order.filter((e) => e.edit !== 'copySheet')
  const inside: readonly Asked[] = [{ edit: 'mergeCells', range: 'Two!A3:B3', how: 'split' }, { edit: 'mergeCells', range: 'Two!A5:B5', how: 'merge' }, { edit: 'setCells', at: 'Two!A1', values: [[9]] }, { edit: 'insertRows', before: 'Two!2', count: 1 }, { edit: 'clearCells', range: 'Two!A1:B3', what: 'everything' }, { edit: 'setHyperlink', at: 'Two!A1', to: 'https://example.com/' }]
  it('S09 S11 both notice it, or both orders end in the same file, with a sum across sheets', () => { expect([...unlikeOrders(book(true), order, moved), ...unlikeOrders(book(true), moved, inside), ...unlikeOrders(book(true), added, moved)]).toEqual([]) })
  it('S09 S11 without such a sum only the tab of a new sheet may stand elsewhere, which nobody is asked about', () => {
    const gone = moved.filter((e) => e.edit === 'deleteSheet')
    expect([...unlikeOrders(book(false), moved, moved), ...unlikeOrders(book(false), moved, inside), ...unlikeOrders(book(false), order, gone), ...unlikeOrders(book(false), added, gone)]).toEqual([])
  })
  it('S09 a sheet that comes last is not asked about when the last one goes', () => { expect([bothClash(book(false), { edit: 'deleteSheet', sheet: 'Four' }, { edit: 'addSheet', name: 'Five' }), bothClash(book(false), { edit: 'deleteRows', rows: 'Two!1' }, { edit: 'addSheet', name: 'Five', position: 3 })]).toEqual([[false, false], [false, false]]) })
})
describe('a table that is given the range it has, while somebody types below it', () => {
  it('E03 T04 asks, because the table would grow, and not when only its name changes', () => {
    const deals = doing(made({ S: { A1: 'Item', B1: 'Price', A2: 'One', B2: 1, A3: 'Two', B3: 2, D1: '=SUM(Deals[Price])' } }, {}), { edit: 'setTable', range: 'S!A1:B3', name: 'Deals' }), below: Asked = { edit: 'setCells', at: 'S!B4', values: [[70]] }
    expect([bothClash(deals, { edit: 'setTable', table: 'Deals', range: 'S!A1:B3' }, below), unlikeOrders(deals, [{ edit: 'setTable', table: 'Deals', range: 'S!A1:B3' }, { edit: 'setTable', table: 'Deals', bandedRows: false }], [below])]).toEqual([[true, true], []])
  })
})
describe('a comment on cells that somebody else sorts', () => {
  it('E03 N01 asks, because the comment goes where its number goes, and not for a comment beside them', () => {
    const sort: Asked = { edit: 'sort', range: 'S!A1:F8', by: [{ column: 'B', descending: true }] }, comment = (at: string): Asked => ({ edit: 'addComment', at, text: 'Why?' })
    expect([bothClash(start(), sort, comment('S!B4')), bothClash(start(), sort, comment('S!H4'))]).toEqual([[true, true], [false, false]])
  })
})
