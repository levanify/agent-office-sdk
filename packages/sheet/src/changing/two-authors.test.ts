import { describe, expect, it } from 'vitest'
import type { OpenSheet } from './on-the-rich-workbook.ts'
import { bothClash, doing, made, type Asked } from './trying-edits.ts'

const type = (at: string, value: string | number): Asked => ({ edit: 'setCells', at: `S!${at}`, values: [[value]] })
const table = (total: string, ...more: readonly Asked[]): OpenSheet => doing(made({ S: { A1: 'Price', B1: 'Qty', C1: 'Value', A2: 10, B2: 3, A3: 20, B3: 4 }, T: { A1: 1 }, U: { A1: 2 } }, { Prices: 'S!$A$2:$A$5' }), { edit: 'setTable', name: 'Deals', range: 'S!A1:C5' }, ...more, type('J1', total))
const name = (called: string, means: string): Asked => ({ edit: 'setName', name: called, means })
const yes = [true, true], no = [false, false]

describe('two people who add to one total', () => {
  for (const [says, start] of [
    ['a column of a table', () => table('=SUM(Deals[Price])')], ['several columns of a table', () => table('=SUM(Deals[[Price]:[Qty]])')], ['a whole table', () => table('=SUM(Deals[#All])')], ['the name of a table alone', () => table('=SUM(Deals)')],
    ['a name', () => table('=SUM(Prices)')], ['a name for a column of a table', () => table('=SUM(Entries)', name('Entries', '=Deals[Price]'))], ['a name inside a name', () => table('=SUM(Outer)', name('Outer', '=Prices'))], ['a name that holds the total', () => table('=AllSold*2', name('AllSold', '=SUM(S!$A$2:$A$5)'))],
    ['a plain range', () => table('=SUM(A2:A5)')], ['sheets one after the other', () => table('=SUM(S:U!A2:A5)')], ['a total under a condition', () => table('=SUMIFS(Deals[Price],Deals[Qty],"<>x")')],
  ] as const) it(`E03 ask each other when the total adds up ${says}`, () => {
    expect(bothClash(start(), type('A4', 100), type('A5', 100))).toEqual(yes)
    expect(bothClash(start(), type('C4', 100), type('E5', 100))).toEqual(no)
  })
  it('E03 ask each other when one entry is on another sheet of the same total', () => {
    expect(bothClash(table('=SUM(T:U!A1:A5)'), { edit: 'setCells', at: 'T!A3', values: [[5]] }, { edit: 'setCells', at: 'U!A4', values: [[5]] })).toEqual(yes)
  })
  it('E03 ask each other when both change how far a formula reaches that is added up', () => {
    const start = doing(made({ S: { A1: 2, A2: 3, C1: '=SEQUENCE(A1)', J1: '=SUM(C1#)' } }))
    expect(bothClash(start, type('C1', '=SEQUENCE(4)'), type('J1', 12))).toEqual(yes)
  })
  it('E03 do not ask when they write in two columns that are added up apart', () => {
    expect(bothClash(table('=SUM(Deals[Price])'), type('A4', 100), type('B4', 100))).toEqual(no)
    expect(bothClash(table('=MAX(Deals[Price])'), type('A4', 100), type('A5', 100))).toEqual(no)
  })
  it('E03 ask each other when a table grows under one entry each', () => {
    expect(bothClash(table('=SUM(Deals[Price])'), type('A4', 100), type('A6', 100))).toEqual(yes)
  })
  it('E03 ask each other when one renames or removes what the other just used', () => {
    const start = table('=SUM(Prices)')
    expect(bothClash(start, type('J5', '=SUM(Deals[Price])'), { edit: 'setTable', table: 'Deals', name: 'Sales' })).toEqual(yes)
    expect(bothClash(start, type('J5', '=SUM(Deals[Price])'), { edit: 'removeTable', table: 'Deals' })).toEqual(yes)
    expect(bothClash(start, type('J5', '=MAX(Prices)'), { edit: 'deleteName', name: 'Prices' })).toEqual(yes)
  })
})

describe('two people who change where cells are', () => {
  const start = (): OpenSheet => table('=SUM(Deals[Price])')
  for (const [says, one, other] of [
    ['cells pushed down, and a new row among them', { edit: 'insertCells', range: 'S!E3:F3', shift: 'down' }, { edit: 'insertRows', before: 'S!7', count: 1 }],
    ['cells pulled to the left, and a number typed far to their right', { edit: 'deleteCells', range: 'S!A7:C8', shift: 'left' }, type('M7', 5)],
    ['cells moved, and a new column where they land', { edit: 'moveCells', from: 'S!E2:F2', to: 'S!G2' }, { edit: 'insertColumns', before: 'S!H', count: 1 }],
    ['cells copied, and a new row among the ones they come from', { edit: 'copyCells', from: 'S!A2:B4', to: 'S!E2' }, { edit: 'insertRows', before: 'S!3', count: 1 }],
    ['a total row, and a number typed where it comes', { edit: 'setTable', table: 'Deals', totals: { Qty: 'sum' } }, type('A6', 57)],
    ['a table made ordinary cells, and a row that the table would take in', { edit: 'removeTable', table: 'Deals' }, { edit: 'insertRows', before: 'S!2', values: [[56]] }],
    ['a table made ordinary cells, and a column typed beside it', { edit: 'removeTable', table: 'Deals' }, type('D2', 50)],
  ] as const) it(`E03 ask each other: ${says}`, () => { expect(bothClash(start(), one, other)).toEqual(yes) })
})

describe('one person clears what another wrote', () => {
  const start = (): OpenSheet => doing(made({ S: { C1: 1, D1: 2, E1: 5, E2: 4 } }))
  const note = { edit: 'setNote', cell: 'S!B1', text: 'approved' }, link = { edit: 'setHyperlink', at: 'S!B1', to: 'https://example.com/' }, rule = { edit: 'setConditionalFormats', range: 'S!B1', rules: [{ when: 'blanks', look: { bold: true } }] }, list = { edit: 'setInputRule', range: 'S!B1', rule: { allow: 'wholeNumber', is: 'greaterThan', value: 0 } }
  for (const [says, theirs] of [['note', note], ['link', link], ['coloured rule', rule], ['rule for what may be typed', list], ['merged cell', { edit: 'mergeCells', range: 'S!B1:B2', how: 'merge' }]] as const) {
    it(`E03 a blank cell copied over a cell asks about its new ${says}`, () => { expect(bothClash(start(), { edit: 'copyCells', from: 'S!A1', to: 'S!B1' }, theirs)).toEqual(yes) })
    it(`E03 everything cleared asks about a new ${says}`, () => { expect(bothClash(start(), { edit: 'clearCells', range: 'S!A1:B2', what: 'everything' }, theirs)).toEqual(yes) })
    it(`E03 cells moved over a cell ask about its new ${says}`, () => { expect(bothClash(start(), { edit: 'moveCells', from: 'S!C1', to: 'S!B1' }, theirs)).toEqual(yes) })
  }
  it('E03 notes cleared, or sorted away, ask about a new note', () => {
    expect(bothClash(start(), { edit: 'clearCells', range: 'S!A1:B2', what: 'notes' }, note)).toEqual(yes)
    expect(bothClash(start(), { edit: 'sort', range: 'S!B1:E2', headings: false, by: [{ column: 'E' }] }, note)).toEqual(yes)
  })
  it('E03 a number and a note in one cell go together, and so do a look and a note', () => {
    expect(bothClash(start(), type('B1', 5), note)).toEqual(no)
    expect(bothClash(start(), { edit: 'setStyle', range: 'S!B1', font: { bold: true } }, note)).toEqual(no)
    expect(bothClash(start(), { edit: 'copyCells', from: 'S!A1', to: 'S!B1', what: 'values' }, note)).toEqual(no)
  })
})
