import { describe, expect, it } from 'vitest'
import { again, faultsOf, formulas, fromFile, shown, type OpenSheet } from './on-the-rich-workbook.ts'
import { doing, made, refusedFor, undone } from './trying-edits.ts'

const deals = (): OpenSheet => doing(made({ S: { A1: 'Price', B1: 'Qty', C1: 'Value', A2: 10, B2: 3, A3: 20, B3: 4, F2: 5 } }), { edit: 'setTable', name: 'Deals', range: 'S!A1:C3' }, { edit: 'mergeCells', range: 'S!F2:G2', how: 'merge' })
const merges = (file: OpenSheet): number => file.reader.sheets.reduce((n, s) => n + s.parts.merges.length, 0)

describe('a merged cell that arrives', () => {
  it('S29 does not come into a table, whether it is copied, moved or inserted', () => {
    const file = deals()
    for (const edit of [{ edit: 'copyCells', from: 'S!F2:G2', to: 'S!A2' }, { edit: 'copyCells', from: 'S!F2:G2', to: 'S!C2' }, { edit: 'moveCells', from: 'S!F2:G2', to: 'S!A2' }, { edit: 'mergeCells', range: 'S!A2:B2', how: 'merge', contentMayGo: true }]) expect(refusedFor(file, edit)).toBe('in_the_way')
    expect(shown(file, 'S!A2 S!B2')).toEqual([10, 3])
    expect([merges(doing(file, { edit: 'copyCells', from: 'S!F2:G2', to: 'S!A8' })), faultsOf(file)]).toEqual([2, []])
  })
  it('S29 comes over no array formula and over no half of another merged cell', () => {
    const file = doing(deals(), { edit: 'setCells', at: 'S!J2', values: [['=SEQUENCE(1,3)']] }, { edit: 'mergeCells', range: 'S!J6:K7', how: 'merge' })
    expect(refusedFor(file, { edit: 'copyCells', from: 'S!F2:G2', to: 'S!K6' })).toBe('in_the_way')
    expect(refusedFor(file, { edit: 'copyCells', from: 'S!F2:G2', to: 'S!J6' })).toBe('in_the_way')
    expect(faultsOf(file)).toEqual([])
  })
  it('S29 hides no number when only its look is copied', () => {
    const file = doing(deals(), { edit: 'setCells', at: 'S!A8', values: [[1, 2]] })
    expect(refusedFor(file, { edit: 'copyCells', from: 'S!F2:G2', to: 'S!A8', what: 'formats' })).toBe('covered')
    expect(merges(doing(file, { edit: 'copyCells', from: 'S!F2:G2', to: 'S!A9', what: 'formats' }))).toBe(2)
  })
})

describe('new rows and columns through a merged cell', () => {
  const total = (): OpenSheet => doing(made({ S: { A1: 1, D4: '=SUM(A1:C3)' } }), { edit: 'mergeCells', range: 'S!A1:B3', how: 'merge' })
  it('S02 bring no number that nobody would see', () => {
    const file = total()
    for (const edit of [{ edit: 'insertRows', before: 'S!2', values: [[999]] }, { edit: 'insertRows', before: 'S!2', values: [[null, 999]] }, { edit: 'insertColumns', before: 'S!B', values: [[999]] }]) expect(refusedFor(file, edit)).toBe('covered')
    expect(shown(file, 'S!D4')).toEqual([1])
  })
  it('S02 do come with numbers beside it, and empty', () => {
    expect(shown(doing(total(), { edit: 'insertRows', before: 'S!2', values: [[null, null, 999]] }), 'S!C2 S!D5')).toEqual([999, 1000])
    expect(shown(doing(total(), { edit: 'insertColumns', before: 'S!B', count: 1 }), 'S!E4')).toEqual([1])
    expect(undone(total(), { edit: 'insertRows', before: 'S!2', count: 2 })).toBe(true)
  })
})

describe('formulas that fill several cells, copied', () => {
  it('S19 a formula that spills fills its own cells again', () => {
    const file = doing(made({ S: { A1: '=SEQUENCE(3)' } }), { edit: 'copyCells', from: 'S!A1:A3', to: 'S!C1' })
    expect([shown(file, 'S!C1 S!C2 S!C3'), formulas(file, 'S!C1 S!C2 S!C3')]).toEqual([[1, 2, 3], ['_xlfn.SEQUENCE(3)', undefined, undefined]])
    expect(shown(doing(file, { edit: 'setCells', at: 'S!C1', values: [['=SEQUENCE(3,1,5)']] }), 'S!C1 S!C2 S!C3')).toEqual([5, 6, 7])
  })
  it('S19 the numbers of a spill copied without its formula stay numbers', () => {
    const file = doing(made({ S: { A1: '=SEQUENCE(3)' } }), { edit: 'copyCells', from: 'S!A2:A3', to: 'S!C1' }, { edit: 'copyCells', from: 'S!A1:A3', to: 'S!E1', what: 'values' })
    expect([shown(file, 'S!C1 S!C2 S!E1 S!E2 S!E3'), formulas(file, 'S!C1 S!E1')]).toEqual([[2, 3, 1, 2, 3], [undefined, undefined]])
  })
  it('S15 an array formula copied whole stays one array formula, and its neighbours move along', () => {
    const rows = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="array" ref="B1:B3">A1:A3*2</f><v>2</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><v>4</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><v>6</v></c></row>'
    const file = doing(fromFile({ sheets: [{ name: 'S', rows }] }), { edit: 'copyCells', from: 'S!A1:B3', to: 'S!E5' })
    expect([shown(file, 'S!E5 S!F5 S!F6 S!F7'), formulas(file, 'S!F5'), refusedFor(file, { edit: 'setCells', at: 'S!F6', values: [[1]] })]).toEqual([[1, 2, 4, 6], ['E5:E7*2'], 'part_of_array'])
    doing(file, { edit: 'setCells', at: 'S!E6', values: [[20]] })
    expect([shown(file, 'S!F6'), shown(again(file), 'S!F5 S!F6 S!F7'), faultsOf(file)]).toEqual([[40], [2, 40, 6], []])
  })
})
