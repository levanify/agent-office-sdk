import { describe, expect, it } from 'vitest'
import { partIn, written } from '../file/made-file.ts'
import { again, faultsOf, fromFile, shown, type OpenSheet } from './on-the-rich-workbook.ts'
import { bothClash, doing, made, refusedFor, undone, type Asked } from './trying-edits.ts'

const deals = (more: Readonly<Record<string, string | number>> = {}): OpenSheet => doing(made({ S: { A1: 'Price', B1: 'Qty', C1: 'Value', A2: 10, B2: 3, A3: 20, B3: 4, ...more } }), { edit: 'setTable', name: 'Deals', range: 'S!A1:C3' })
const holdings = (file: OpenSheet): OpenSheet => doing(file, { edit: 'setCells', at: 'S!E1', values: [['Name', 'P', 'Tax'], ['aa', 50, 1], ['bb', 10, 2], ['cc', 60, 3]] }, { edit: 'setTable', name: 'Holdings', range: 'S!E1:G4' })
const rowsShown = (file: OpenSheet, last: number): readonly number[] => { const [sheet] = file.reader.sheets; return Array.from({ length: last }, (_, i) => i + 1).filter((row) => { const key = sheet?.rows.keyAt(row); return key !== undefined && sheet?.rowSizes.get(key)?.hidden !== true }) }

describe('a table keeps its columns when it moves', () => {
  for (const [says, edit] of [['cut and pasted sideways', { edit: 'moveCells', from: 'S!A1:C3', to: 'S!F1' }], ['cut and pasted down and sideways', { edit: 'moveCells', from: 'S!A1:C3', to: 'S!D6' }], ['pushed by new cells', { edit: 'insertCells', range: 'S!A1:B3', shift: 'right' }]] as const) it(`S11 ${says}`, () => {
    const file = doing(deals(), { edit: 'setCells', at: 'S!J20', values: [['=SUM(Deals[Price])', '=SUM(Deals[Qty])', '=SUM(Deals[#Data])']] }, { edit: 'setFilter', range: 'Deals', columns: [{ column: 'Qty', conditions: [{ is: 'greaterThan', value: 1 }] }] })
    expect(undone(file, edit)).toBe(true)
    doing(file, edit)
    expect(shown(file, 'S!J20 S!K20 S!L20')).toEqual([30, 7, 37])
    expect(shown(again(file), 'S!J20 S!K20 S!L20')).toEqual([30, 7, 37])
    const [table] = file.reader.sheets[0]?.parts.tables ?? []
    expect(table?.filter?.columns.map((c) => c.column)).toEqual(table?.columns.filter((c) => c.name === 'Qty').map((c) => c.column))
    expect(faultsOf(file)).toEqual([])
  })
  it('E03 two people notice it when a table that one of them makes larger reaches the cell of the other', () => {
    const cell = (at: string): Asked => ({ edit: 'setCells', at: `S!${at}`, values: [[7]] }), wider: Asked = { edit: 'setTable', table: 'Deals', range: 'S!A1:C4' }, fresh: Asked = { edit: 'setTable', range: 'S!A1:B3' }
    for (const at of ['A5', 'C5', 'D4']) expect([at, bothClash(deals(), wider, cell(at))]).toEqual([at, [true, true]])
    for (const at of ['A6', 'E2', 'D5']) expect([at, bothClash(deals(), wider, cell(at))]).toEqual([at, [false, false]])
    expect([bothClash(made({ S: { A1: 'Price', B1: 'Qty' } }), fresh, cell('C2')), bothClash(made({ S: { A1: 'Price', B1: 'Qty' } }), fresh, cell('D2'))]).toEqual([[true, true], [false, false]])
  })
  it('E03 two people notice it when a table that grows with a new row or column reaches the cell of the other', () => {
    const cells = (at: string, ...values: readonly (readonly unknown[])[]): Asked => ({ edit: 'setCells', at: `S!${at}`, values }), row = cells('A4', [30]), column = cells('D2', [5]), block = cells('A4', [30, 1, 2, 3], [40, 1, 2, 3])
    for (const [one, reached, free] of [[row, ['A5', 'C5', 'D4'], ['A6', 'D2', 'B4', 'E1']], [column, ['E1', 'E3', 'D4'], ['F2', 'A4', 'D3', 'A5']], [block, ['A6', 'E2', 'D6', 'E5'], ['A7', 'F2']]] as const) {
      for (const at of reached) expect([one.edit, at, bothClash(deals(), one, cells(at, [7]))]).toEqual([one.edit, at, [true, true]])
      for (const at of free) expect([one.edit, at, bothClash(deals(), one, cells(at, [7]))]).toEqual([one.edit, at, [false, false]])
    }
  })
  it('S11 lands on no part of another table, a merged cell or a filter', () => {
    const file = holdings(deals())
    expect(refusedFor(file, { edit: 'moveCells', from: 'S!A1:C3', to: 'S!E2' })).toBe('in_the_way')
    expect(refusedFor(file, { edit: 'moveCells', from: 'S!A1:C3', to: 'S!C3' })).toBe('in_the_way')
    doing(file, { edit: 'mergeCells', range: 'S!A10:B10', how: 'merge' }, { edit: 'setCells', at: 'S!J1', values: [['x', 'y'], [1, 2]] }, { edit: 'setFilter', range: 'S!J1:K2', columns: [] })
    expect([refusedFor(file, { edit: 'moveCells', from: 'S!A1:C3', to: 'S!B9' }), refusedFor(file, { edit: 'moveCells', from: 'S!A10:B10', to: 'S!F3' }), refusedFor(file, { edit: 'moveCells', from: 'S!A1:C3', to: 'S!H2' })]).toEqual(['would_split', 'in_the_way', 'in_the_way'])
    expect(shown(file, 'S!E2 S!F2 S!G2')).toEqual(['aa', 50, 1])
  })
  it('S11 does not grow over a merged cell, with a total row or by typing', () => {
    const file = doing(deals(), { edit: 'mergeCells', range: 'S!A4:B4', how: 'merge' })
    expect(refusedFor(file, { edit: 'setTable', table: 'Deals', totals: { Price: 'sum' } })).toBe('in_the_way')
    doing(file, { edit: 'setCells', at: 'S!A4', values: [[5]] })
    expect(faultsOf(file)).toEqual([])
    expect(shown(doing(file, { edit: 'setCells', at: 'S!J1', values: [['=SUM(Deals[Price])']] }), 'S!J1')).toEqual([30])
  })
  it('S29 a merge of one column across rows is refused, because each row has one cell', () => { expect(refusedFor(deals(), { edit: 'mergeCells', range: 'S!F2:F4', how: 'across' })).toBe('in_the_way') })
  it('S11 the name of a table alone is followed as well', () => {
    const file = doing(deals(), { edit: 'setCells', at: 'S!J1', values: [['=SUM(Deals)']] }, { edit: 'setTable', table: 'Deals', name: 'Sales' }, { edit: 'copySheet', sheet: 'S', name: 'T' }, { edit: 'setCells', at: 'T!A2', values: [[1000]] })
    expect(shown(file, 'S!J1 T!J1')).toEqual([37, 1027])
    doing(file, { edit: 'removeTable', table: 'Sales' }, { edit: 'setCells', at: 'S!A2', values: [[0]] })
    expect(shown(file, 'S!J1')).toEqual([27])
  })
  it('S11 never takes a filled cell, another table or a merged cell into its total row', () => {
    const start = (...more: readonly Asked[]): OpenSheet => doing(deals({ D1: 'Fee', D2: 1, D3: 2, E1: '=SUM(D2:D4)' }), { edit: 'setTable', table: 'Deals', totals: { Price: 'sum' } }, ...more), wider = { edit: 'setTable', table: 'Deals', range: 'S!A1:D3' }
    const money: Asked = { edit: 'setCells', at: 'S!D4', values: [[777]] }, other: readonly Asked[] = [{ edit: 'setCells', at: 'S!D4', values: [['Principal', 'Rate'], [5, 6]] }, { edit: 'setTable', name: 'Loans', range: 'S!D4:E5' }]
    for (const edit of [wider, { ...wider, totals: { Price: 'sum' } }]) {
      expect(refusedFor(start(money), edit)).toBe('in_the_way')
      expect(refusedFor(start(...other), edit)).toBe('in_the_way')
      expect(refusedFor(start({ edit: 'mergeCells', range: 'S!D4:E4', how: 'merge' }), edit)).toBe('in_the_way')
      expect(bothClash(start(), edit, money)).toEqual([true, true])
      const file = start()
      expect(undone(file, edit)).toBe(true)
      expect([shown(doing(file, edit), 'S!A4 S!D4 S!E1'), faultsOf(file)]).toEqual([[30, null, 3], []])
    }
    expect(shown(doing(start(money), { edit: 'setTable', table: 'Deals', bandedRows: false }), 'S!D4 S!E1')).toEqual([777, 780])
    expect(shown(doing(start(), { ...wider, totals: { Fee: 'sum' } }), 'S!A4 S!D4')).toEqual(['Total', 3])
  })
  it('S11 a narrower table takes its totals with it, and one without totals leaves the cells beside it', () => {
    const start = (): OpenSheet => doing(deals({ D4: 777 }), { edit: 'setTable', table: 'Deals', totals: { Price: 'sum', Qty: 'sum' } }, { edit: 'setCells', at: 'S!C4', values: [['of both']] }), narrow = { edit: 'setTable', table: 'Deals', range: 'S!A1:A3' }
    const file = start()
    expect(undone(file, narrow)).toBe(true)
    expect([shown(doing(file, narrow), 'S!A4 S!B4 S!C4 S!D4'), faultsOf(file)]).toEqual([[30, null, null, 777], []])
    expect(shown(doing(start(), { edit: 'setTable', table: 'Deals', range: 'S!A1:D3', totals: false }), 'S!A4 S!B4 S!C4 S!D4')).toEqual([null, null, null, 777])
  })
  it('S11 asks before a total takes the place of a number with a source', () => {
    const file = doing(deals(), { edit: 'citeSource', at: 'S!A4', note: 'Reviewed' }), totals = { edit: 'setTable', table: 'Deals', totals: { Price: 'sum' } }
    expect(refusedFor(file, totals)).toBe('linked')
    doing(file, { ...totals, linksMayGo: true })
    expect(file.reader.margin.sources).toEqual([])
  })
  it('S15 a sensitivity table lies in no part of a table, a merged cell or an array', () => {
    const file = doing(made({ S: { A1: 'Price', B1: 'Qty', C1: 'Value', A2: 1, B2: 2, A3: 2, B3: 5, A4: 3, B4: 7, C2: '=F1*10', F1: 3 } }), { edit: 'setTable', name: 'Deals', range: 'S!A1:C4' }), table = { edit: 'setSensitivityTable', range: 'S!B2:C4', columnInput: 'S!F1' }
    expect(refusedFor(file, table)).toBe('in_the_way')
    expect(refusedFor(file, { ...table, mayCover: true })).toBe('in_the_way')
    doing(file, { edit: 'setCells', at: 'S!H2', values: [[null, '=F1*10'], [5, null], [7, null]] }, { edit: 'setFilter', range: 'S!H1:I9', columns: [] }, { ...table, range: 'S!H2:I4' })
    expect(shown(file, 'S!I3 S!I4')).toEqual([50, 70])
  })
  for (const [says, formula, worth] of [
    ['the new name of the table', '=LET(Temp,5,SUM(Deals)+Temp)', 42], ['the new name, used before it is given', '=LET(a,SUM(Deals),Temp,a+1,Temp)', 38], ['the old name of the table', '=LET(Deals,50,Deals*2)', 100], ['the old name, worked out from the table', '=LET(Deals,SUM(Deals),Deals*2)', 74],
    ['the new name in a function', '=LAMBDA(Temp,SUM(Deals)*Temp)(2)', 74], ['both names', '=LET(Temp,1,Deals,2,Temp+Deals)+SUM(Deals)', 40], ['a column', '=LET(Temp,5,SUM(Deals[Price])+Temp)', 35], ['a name inside a name', '=LET(x,LET(Temp,3,SUM(Deals)*Temp),x+SUM(Deals))', 148],
  ] as const) it(`S11 a formula keeps its names when a table is renamed or removed: ${says}`, () => {
    const start = (): OpenSheet => doing(deals(), { edit: 'setCells', at: 'S!J1', values: [[formula]] })
    expect(shown(start(), 'S!J1')).toEqual([worth])
    for (const edit of [{ edit: 'setTable', table: 'Deals', name: 'Temp' }, { edit: 'removeTable', table: 'Deals' }]) {
      const file = start()
      expect(undone(file, edit)).toBe(true)
      doing(file, edit, { edit: 'setCells', at: 'S!A2', values: [[11]] }, { edit: 'setCells', at: 'S!A2', values: [[10]] })
      expect([shown(file, 'S!J1'), shown(again(file), 'S!J1'), faultsOf(file)]).toEqual([[worth], [worth], []])
    }
    const copy = doing(start(), { edit: 'copySheet', sheet: 'S', name: 'T' })
    expect([shown(copy, 'S!J1 T!J1'), shown(again(copy), 'S!J1 T!J1')]).toEqual([[worth, worth], [worth, worth]])
  })
})

describe('rows that a filter hides', () => {
  const list = (...hidden: readonly object[]): OpenSheet => doing(made({ S: { A1: 'Price', B1: 'Qty', C1: 'Value', A2: 10, B2: 1, C2: 10, A3: 20, B3: 2, C3: 40, A4: 30, B4: 3, C4: 90, F1: '=SUBTOTAL(9,C2:C4)', F2: '=SUBTOTAL(109,C2:C4)' } }), ...hidden.map((h) => ({ edit: 'setHidden', hidden: true, ...h })), { edit: 'setFilter', range: 'S!A1:C4', columns: [{ column: 'Qty', conditions: [{ is: 'greaterThan', value: 1 }] }] })
  it('S13 come back when the filtered column is deleted', () => {
    const file = list()
    expect(shown(file, 'S!F1 S!F2')).toEqual([130, 130])
    expect(undone(file, { edit: 'deleteColumns', columns: 'S!B:B' })).toBe(true)
    doing(file, { edit: 'deleteColumns', columns: 'S!B:B' })
    expect([rowsShown(file, 4), shown(file, 'S!E1 S!E2'), shown(again(file), 'S!E1 S!E2')]).toEqual([[1, 2, 3, 4], [140, 140], [140, 140]])
  })
  it('S13 stay hidden when another column is deleted, or when another filter still hides them', () => {
    const file = doing(list(), { edit: 'deleteColumns', columns: 'S!A:A' })
    expect(rowsShown(file, 4)).toEqual([1, 3, 4])
    const two = doing(list(), { edit: 'setFilter', range: 'S!A1:C4', columns: [{ column: 'Qty', conditions: [{ is: 'greaterThan', value: 1 }] }, { column: 'Value', conditions: [{ is: 'lessThan', value: 50 }] }] }, { edit: 'deleteColumns', columns: 'S!B:B' })
    expect(rowsShown(two, 4)).toEqual([1, 2, 3])
  })
  it('S08 are apart from rows hidden by hand, also in a file that comes back', () => {
    const file = doing(list(), { edit: 'setHidden', rows: 'S!3:3', hidden: true })
    expect([shown(file, 'S!F1 S!F2'), shown(again(file), 'S!F1 S!F2')]).toEqual([[130, 90], [130, 90]])
    expect([...again(file).reader.sheets[0]?.rowSizes.values() ?? []].map((s) => [s.hidden, s.filtered])).toEqual([[true, true], [true, undefined]])
    doing(file, { edit: 'setHidden', rows: 'S!2:2', hidden: false })
    expect(shown(file, 'S!F1')).toEqual([140])
  })
  it('S11 come back with the table made ordinary cells, and with its filter taken away', () => {
    const table = (): OpenSheet => doing(deals(), { edit: 'setFilter', range: 'Deals', columns: [{ column: 'Qty', conditions: [{ is: 'greaterThan', value: 3 }] }] })
    expect(rowsShown(table(), 3)).toEqual([1, 3])
    expect(rowsShown(doing(table(), { edit: 'removeTable', table: 'Deals' }), 3)).toEqual([1, 2, 3])
    expect(rowsShown(doing(table(), { edit: 'setTable', table: 'Deals', filter: false }), 3)).toEqual([1, 2, 3])
    expect(rowsShown(doing(table(), { edit: 'moveCells', from: 'S!A1:C3', to: 'S!F10' }), 12)).toHaveLength(12)
    expect(undone(table(), { edit: 'removeTable', table: 'Deals' })).toBe(true)
  })
  it('S13 stay hidden in a file whose filter only Excel can work out', () => {
    const rows = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>1</v></c></row><row r="2" hidden="1"><c r="A2"><v>5</v></c><c r="B2"><v>2</v></c></row><row r="3"><c r="A3"><v>6</v></c><c r="B3"><v>3</v></c></row>'
    const file = fromFile({ sheets: [{ name: 'S', rows, after: '<autoFilter ref="A1:B3"><filterColumn colId="0"><dynamicFilter type="aboveAverage"/></filterColumn></autoFilter>' }] })
    expect(rowsShown(doing(file, { edit: 'deleteColumns', columns: 'S!B:B' }), 3)).toEqual([1, 3])
    expect(rowsShown(doing(file, { edit: 'deleteColumns', columns: 'S!A:A' }), 3)).toEqual([1, 2, 3])
  })
  const two = (): OpenSheet => doing(deals(), { edit: 'setCells', at: 'S!E1', values: [['Group'], [5], [1]] }, { edit: 'setTable', name: 'Flags', range: 'S!E1:E3' }, { edit: 'setCells', at: 'S!G1', values: [['=SUBTOTAL(9,A2:A3)']] })
  const over = (range: string, column: string, value: number): Asked => ({ edit: 'setFilter', range, columns: [{ column, conditions: [{ is: 'greaterThan', value }] }] }), off = (range: string): Asked => ({ edit: 'setFilter', range, columns: [] })
  it('S13 stay hidden while any of several filters hides them, in any order', () => {
    const one = over('Deals', 'Qty', 3), other = over('Flags', 'Group', 1)
    for (const order of [[one, other], [other, one]]) {
      const file = doing(two(), ...order)
      expect([rowsShown(file, 3), shown(file, 'S!G1'), shown(again(file), 'S!G1')]).toEqual([[1], [0], [0]])
      expect(shown(doing(doing(two(), ...order), off('Flags')), 'S!G1')).toEqual([20])
      expect(shown(doing(doing(two(), ...order), off('Deals')), 'S!G1')).toEqual([10])
      expect(shown(doing(doing(two(), ...order), { edit: 'removeTable', table: 'Deals' }), 'S!G1')).toEqual([10])
      expect(shown(doing(doing(two(), ...order), off('Deals'), off('Flags')), 'S!G1')).toEqual([30])
      expect(undone(file, off('Flags'))).toBe(true)
    }
  })
  it('S13 of a table and of the sheet stay apart', () => {
    const file = doing(deals(), { edit: 'setCells', at: 'S!E1', values: [['Group'], [5], [1]] }, over('S!E1:E3', 'Group', 1), over('Deals', 'Qty', 3), { edit: 'setFilter', range: 'S!E1:E3', columns: null })
    expect(rowsShown(file, 3)).toEqual([1, 3])
  })
  it('S11 come back when the table or its filter no longer reaches them', () => {
    const file = doing(made({ S: { A1: 'Price', B1: 'Qty', C1: 'Value', A2: 10, B2: 3, A3: 20, B3: 4, A4: 30, B4: 1, F1: '=SUBTOTAL(9,A2:A4)' } }), { edit: 'setTable', name: 'Deals', range: 'S!A1:C4' }, over('Deals', 'Qty', 2))
    expect(shown(file, 'S!F1')).toEqual([30])
    expect(undone(file, { edit: 'setTable', table: 'Deals', range: 'S!A1:C3' })).toBe(true)
    doing(file, { edit: 'setTable', table: 'Deals', range: 'S!A1:C3' })
    expect([shown(file, 'S!F1'), shown(again(file), 'S!F1'), rowsShown(file, 4)]).toEqual([[60], [60], [1, 2, 3, 4]])
  })
})

describe('references over several sheets', () => {
  const months = (): OpenSheet => made({ Jan: { A1: 10, A2: 3 }, Feb: { A1: 20, A2: 6 }, Mar: { A1: 30, A2: 9 }, S: { D1: '=SUM(Jan:Mar!A1)', D2: '=SUM(Jan:Mar!A2)' } })
  it('S09 keep their rows when their first or last sheet is deleted', () => {
    const file = doing(months(), { edit: 'insertRows', before: 'Feb!1', values: [[80]] })
    expect(undone(file, { edit: 'deleteSheet', sheet: 'Jan' })).toBe(true)
    expect(shown(doing(file, { edit: 'deleteSheet', sheet: 'Jan' }), 'S!D1 S!D2')).toEqual([110, 29])
    expect(shown(doing(file, { edit: 'deleteSheet', sheet: 'Mar' }), 'S!D1 S!D2')).toEqual([80, 20])
    expect(shown(again(file), 'S!D1 S!D2')).toEqual([80, 20])
  })
  it('S10 keep their rows in names and in rules, as they do in cells', () => {
    const file = doing(months(), { edit: 'setName', name: 'GroupAmount', means: '=SUM(Jan:Mar!$A$1)' }, { edit: 'setCells', at: 'S!A1', values: [['=GroupAmount', '=SUM(Jan:Mar!A1)']] }, { edit: 'setConditionalFormats', range: 'S!A1', rules: [{ when: 'formula', formula: '=SUM(Jan:Mar!$A$1)>100', look: { bold: true } }] })
    expect(undone(file, { edit: 'insertRows', before: 'Jan!1', values: [[80]] })).toBe(true)
    doing(file, { edit: 'insertRows', before: 'Jan!1', values: [[80]] })
    expect([shown(file, 'S!A1 S!B1'), shown(again(file), 'S!A1 S!B1')]).toEqual([[130, 130], [130, 130]])
    expect(partIn(written(file.reader).bytes, 'xl/worksheets/sheet5.xml')).toContain('SUM(Jan:Mar!$A$1)&gt;100')
    doing(file, { edit: 'deleteRows', rows: 'Jan!1:1' })
    expect(shown(file, 'S!A1 S!B1')).toEqual([60, 60])
  })
})
