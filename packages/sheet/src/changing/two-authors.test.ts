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
  for (const [says, start] of [
    ['a name for a name that adds up', () => table('=OuterGain', name('Gain', '=SUM(Prices)'), name('OuterGain', '=Gain'))], ['names three deep', () => table('=1+Last', name('Gain', '=SUM(Prices)'), name('Middle', '=Gain*2'), name('Last', '=Middle'))],
    ['a range that OFFSET works out', () => table('=SUM(OFFSET(A1,0,0,5))')], ['a range that a text names', () => table('=SUM(INDIRECT("A1:A5"))')], ['a name that grows with its column', () => table('=SUM(Grows)', name('Grows', '=OFFSET(S!$A$1,0,0,COUNTA(S!$A:$A))'))],
    ['a range between two cells that are worked out', () => table('=SUM(A1:INDEX(A:A,5))')], ['a range with a name of its own in the formula', () => table('=LET(x,A2:A5,SUM(x))')], ['a range with the name of a table in the formula', () => table('=LET(Deals,A2:A5,SUM(Deals))')], ['a function of its own', () => table('=Adds(A2:A5)', name('Adds', '=LAMBDA(r,SUM(r))'))],
  ] as const) it(`E03 ask each other when the total adds up ${says}`, () => {
    expect(bothClash(start(), type('A4', 100), type('A5', 100))).toEqual(yes)
  })
  it('E03 ask when one writes a total over cells that only its result knows, and the other a number', () => {
    const start = table('=1')
    for (const total of ['=SUM(OFFSET(A1,0,0,5))', '=SUM(INDIRECT("A1:A5"))']) expect(bothClash(start, type('K1', total), type('A4', 100)), total).toEqual(yes)
    expect(bothClash(start, type('K1', '=SUM(OFFSET(A1,0,0,5))'), { edit: 'setCells', at: 'T!A3', values: [[5]] })).toEqual(no)
  })
  it('E03 do not ask when a name of the formula itself hides the table', () => {
    expect(bothClash(table('=LET(Deals,E1:E9,SUM(Deals))'), type('A4', 100), type('A5', 100))).toEqual(no)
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

describe('two people and a reference over several sheets', () => {
  const months = (total: string): OpenSheet => made({ Jan: { A2: 1, A3: 2, A6: 3 }, Feb: { A2: 10, A3: 20, A6: 30 }, Mar: { A2: 100, A3: 200, A6: 300 }, Apr: { A2: 5 }, All: { A1: total } })
  const gone = (sheet: string): Asked => ({ edit: 'deleteSheet', sheet }), row = (before: string): Asked => ({ edit: 'insertRows', before, count: 1 }), move = (sheet: string, position: number): Asked => ({ edit: 'moveSheet', sheet, position })
  const two = (): OpenSheet => months('=SUM(Feb:Mar!A2:A6)'), three = (): OpenSheet => months('=SUM(Jan:Mar!A2:A6)'), plain = (): OpenSheet => months('=SUM(Jan!A2:A6)')
  for (const [says, start, one, other] of [
    ['its last but one sheet deleted, and a row inside', two, gone('Mar'), row('Feb!5')], ['its first sheet deleted, and a row above', two, gone('Feb'), row('Mar!1')], ['a sheet deleted, and a column before', two, gone('Mar'), { edit: 'insertColumns', before: 'Feb!A', count: 1 }],
    ['a sheet deleted, and a row deleted', two, gone('Mar'), { edit: 'deleteRows', rows: 'Feb!1:1' }], ['a sheet deleted, and its cells moved', two, gone('Mar'), { edit: 'moveCells', from: 'Feb!A2:A6', to: 'Feb!F2' }], ['the same through a name', () => doing(months('=SUM(Span)'), { edit: 'setName', name: 'Span', means: '=Feb:Mar!$A$2:$A$6' }), gone('Mar'), row('Feb!5')],
    ['its last sheet deleted, and another one moved in front of it', three, gone('Mar'), move('Apr', 3)], ['its last sheet deleted, and a new one in front of it', three, gone('Mar'), { edit: 'addSheet', name: 'New', position: 3 }],
    ['its last sheet moved, and a new one where it lands', three, move('Mar', 2), { edit: 'addSheet', name: 'New', position: 2 }], ['a sheet moved, and a copy of the sheet it comes after', three, move('Apr', 2), { edit: 'copySheet', sheet: 'Jan', name: 'Copy' }],
    ['a formula that reads it, and a row above on its first sheet', plain, { edit: 'setCells', at: 'All!C1', values: [['=SUM(Jan:Mar!A3)']] }, row('Jan!1')], ['a sheet copied, and a row in it', plain, { edit: 'copySheet', sheet: 'Jan', name: 'Copy' }, row('Jan!3')], ['a sheet deleted, and a row with numbers in it', plain, gone('Apr'), { edit: 'insertRows', before: 'Apr!2', values: [[7]] }],
  ] as const) it(`E03 ask each other: ${says}`, () => { expect(bothClash(start(), one, other)).toEqual(yes) })
  for (const [says, start, one, other] of [
    ['a sheet deleted while two others stay, and a row in one of them', three, gone('Mar'), row('Feb!3')], ['a sheet deleted, and a row below what is read', two, gone('Mar'), row('Feb!9')], ['a sheet deleted, and a number typed into another', two, gone('Mar'), { edit: 'setCells', at: 'Feb!A3', values: [[7]] }],
    ['a sheet deleted that nothing over sheets reads, and a row elsewhere', plain, gone('Mar'), row('Feb!3')], ['a sheet deleted, and a new one at the end', three, gone('Mar'), { edit: 'addSheet', name: 'New' }], ['a sheet moved, and a new one, with no such reference', plain, move('Mar', 1), { edit: 'addSheet', name: 'New', position: 2 }],
    ['two new sheets at the same place', three, { edit: 'addSheet', name: 'New', position: 2 }, { edit: 'addSheet', name: 'Other', position: 2 }], ['two sheets deleted', three, gone('Jan'), gone('Mar')], ['a formula that reads it, and a row below what it reads', plain, { edit: 'setCells', at: 'All!C1', values: [['=SUM(Jan:Mar!A3)']] }, row('Jan!5')],
  ] as const) it(`E03 do not ask: ${says}`, () => { expect(bothClash(start(), one, other)).toEqual(no) })
})

describe('one who changes the size of a table and one who works at its edge', () => {
  const narrower: Asked = { edit: 'setTable', table: 'Deals', range: 'S!A1:A5' }
  it('E03 R08 ask each other when the other opens a column in it, and not when he only adds it up', () => {
    expect(bothClash(table('=SUM(Deals[Price])'), narrower, { edit: 'insertColumns', before: 'S!B', count: 1 })).toEqual(yes)
    expect(bothClash(table('=SUM(Deals[Price])'), narrower, type('J9', '=ROWS(Deals[Price])'))).toEqual(no)
  })
})
