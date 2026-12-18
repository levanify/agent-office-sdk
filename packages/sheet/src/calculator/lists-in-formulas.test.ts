import { isRefusal, type RawEdit } from '@office/core'
import { describe, expect, it } from 'vitest'
import { columnLetters } from '../model/address.ts'
import { shownValue } from '../model/cell.ts'
import { atNine, contextOf, openSheet } from '../changing/on-the-rich-workbook.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { writtenWorkbook, type WrittenCell } from './written-workbook.ts'

function typed(cells: { readonly [address: string]: WrittenCell }, ...formulas: readonly string[]): readonly unknown[] {
  const file = openSheet(saveSnapshot(writtenWorkbook({ sheets: { S: cells } })))
  for (const [i, formula] of formulas.entries()) {
    const done = file.request([{ edit: 'setCells', at: `S!${columnLetters(26 + i)}1`, values: [[`=${formula}`]] }], contextOf('u_1', `n${i}x`), atNine)
    if (isRefusal(done) || 'refusal' in done) throw new Error(JSON.stringify(done))
  }
  return formulas.map((_, i) => { const at = file.reader.sheetNamed('S'), row = at?.rows.keyAt(1), column = at?.columns.keyAt(26 + i), value = row === undefined || column === undefined ? null : shownValue(at?.cell(row, column)); return typeof value === 'object' && value !== null ? value.error : value })
}

describe('formulas that work on whole lists', () => {
  it('N05 works out every element where a pair of inputs repeats', () => {
    expect(typed({ A1: 1, A2: 2, A3: 2, C1: 1, C2: 2 }, 'SUM(COUNTIFS(A1:A3,C1:C2))', 'SUM(IFS(A1:A3>1,A1:A3,TRUE,0))', 'SUM(COUNTIF(A1:A3,C1:C2))', 'SUM(COUNTIFS(A1:A3,">0",A1:A3,C1:C2))')).toEqual([3, 4, 3, 3])
  })
  it('N05 takes the size of OFFSET from its range where it is left out', () => {
    const cells = { A1: 1, B1: 4, A2: 2, B2: 8 }
    expect(typed(cells, 'SUM(OFFSET(A1:B2,0,0,1)*10)', 'SUM(OFFSET(A1:B2,0,0,1,2)*10)', 'SUM(OFFSET(A1:B2,0,0,,1)*10)', 'OFFSET(A1:B2,0,0,1,1)*10')).toEqual([50, 50, 30, 10])
  })
  it('N05 counts the zeros that a formula makes of empty cells at the end of a range', () => {
    const [slope, smallest, largest, middle] = typed({ A1: 1, A2: 2, B1: 2, B2: 3 }, 'SLOPE(B1:B4+0,A1:A4+0)', 'AGGREGATE(15,6,A1:A4+0,1)', 'AGGREGATE(14,6,A1:A4-5,4)', 'AGGREGATE(17,6,A1:A4+0,2)')
    expect([slope, smallest, largest, middle]).toEqual([17 / 11, 0, -5, 0.5])
  })
  it('N05 works out a list of 500,000 cells', () => {
    expect(typed({ A1: 1, A500000: 2 }, 'SUM(IF(A1:A500000>0,A1:A500000,0))', 'SUM(IFERROR(A1:A500000*1,0))')).toEqual([3, 3])
  })
  it('N05 takes the data of a table by its name alone', () => {
    const file = openSheet(saveSnapshot(writtenWorkbook({ sheets: { S: { A1: 'x', B1: 'y', A2: 1, B2: 3, A3: 2, B3: 4 } } })))
    const ask = (edit: RawEdit): void => { const done = file.request([edit], contextOf('u_1', `n${edit.edit}`), atNine); if ('refusal' in done) throw new Error(JSON.stringify(done)) }
    ask({ edit: 'setTable', name: 'T', range: 'S!A1:B3' })
    ask({ edit: 'setCells', at: 'S!D1', values: [['=SUM(T)', '=ROWS(T)', '=SUM(INDIRECT("T"))', '=T']] })
    const cell = (column: number, row = 1): unknown => { const at = file.reader.sheetNamed('S'), r = at?.rows.keyAt(row), c = at?.columns.keyAt(column); return r === undefined || c === undefined ? undefined : shownValue(at?.cell(r, c)) }
    expect([cell(4), cell(5), cell(6), cell(7), cell(8, 2)]).toEqual([10, 2, 10, 1, 4])
  })
  it('N09 makes #NUM! of a number that is too large, before anything else uses it', () => {
    expect(typed({ A1: 1e300 }, 'IFERROR(1E+300*1E+20,99)', 'ISERROR(A1*1E+20)', '1/(1E+300*1E+20)', 'IFERROR(SUM(A1*1E8,A1*1E8)*1E1,1)', 'COUNT(A1:A1*1E+20)', 'IFERROR(PRODUCT(A1,A1),5)', 'SUM(IFERROR(MMULT(A1:A1,A1:A1),7))', '-(A1*A1)')).toEqual([99, true, '#NUM!', 1, 0, 5, 7, '#NUM!'])
  })
  it('N05 finds words that begin with # and are no error', () => {
    expect(typed({ A1: '#USD', A2: '=1/0', A3: 'x', B1: 30, B2: 4, B3: 5 }, 'SUMIF(A1:A3,"#USD",B1:B3)', 'SUMIF(A1:A3,"<>#usd",B1:B3)', 'SUMIF(A1:A3,"#DIV/0!",B1:B3)', 'COUNTIF(A1:A3,"<>#div/0!")', 'COUNTIF(A1:A3,"#U*")')).toEqual([30, 9, 4, 2, 1])
  })
})
