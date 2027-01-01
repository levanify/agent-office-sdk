import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { UserText, isRefusal } from '@office/core'
import type { SheetArea } from '../model/cell.ts'
import { RowKey, TableId } from '../model/ids.ts'
import type { PlacedCell } from './calculate.ts'
import { notCalculated, passesErrorsOn } from './error-flow.ts'
import { readFormula } from './formula-text.ts'
import { couldSwallow, dependents, precedents } from './trace.ts'
import { WorkedWorkbook, resultOfFormula, worked } from './worked-workbook.ts'

const at = ({ book }: WorkedWorkbook, address: string): PlacedCell => {
  const found = book.find(address)
  if (found === undefined) throw new Error(`There is no ${address}`)
  return { sheet: found.sheet.id, row: found.area.fromRow, column: found.area.fromColumn }
}
const nameOf = ({ book }: WorkedWorkbook, { sheet, row, column }: PlacedCell): string => {
  const on = book.sheet(sheet),
    r = on?.rows.positionOf(row),
    c = on?.columns.positionOf(column)
  return `${on?.name ?? ''}!R${r ?? 0}C${c ?? 0}`
}
const areaName = (made: WorkedWorkbook, { sheet, area }: SheetArea): string =>
  `${nameOf(made, { sheet, row: area.fromRow, column: area.fromColumn })}:${nameOf(made, { sheet, row: area.toRow, column: area.toColumn }).replace(/^.*!/, '')}`
const formulaIn = (made: WorkedWorkbook, text: string) => {
  const [sheet] = made.book.sheets,
    read = sheet === undefined ? undefined : readFormula(text, { book: made.book, sheet })
  if (read === undefined || isRefusal(read)) throw new Error(`Cannot read ${text}`)
  return read
}
describe('what a formula reads, and what reads it', () => {
  it('N11 shows the cells that OFFSET and a name lead to, and who reads an empty cell', () => {
    const made = worked(
        { A1: 1, A2: 2, B1: '=OFFSET(A1,A1,0)+Pick', C1: '=SUM(A1:A9)' },
        { names: { Pick: '=S!$D$4' } },
      ),
      b1 = at(made, 'S!B1'),
      a5 = at(made, 'S!A5')
    expect(
      precedents(made.book, b1.sheet, b1.row, b1.column)
        .map((a) => areaName(made, a))
        .sort(),
    ).toEqual(['S!R1C1:R1C1', 'S!R2C1:R2C1', 'S!R4C4:R4C4'])
    expect(dependents(made.book, a5.sheet, a5.row, a5.column).map((p) => nameOf(made, p))).toEqual(['S!R1C3'])
  })
  it('N13 finds every formula that could hide an error, also in a branch that it does not take now', () => {
    const made = worked({
      A1: 0,
      B1: 5,
      C1: '=IF(A1,B1,7)',
      D1: '=IFERROR(C1,0)',
      E1: '=SUM(B1)',
      F1: '=COUNT(E1)',
      G1: '=C1*2',
    })
    expect(
      couldSwallow(made.book, [at(made, 'S!B1')])
        .map((p) => nameOf(made, p))
        .sort(),
    ).toEqual(['S!R1C4', 'S!R1C6'])
  })
  it('N14 names what we cannot calculate, and takes an unknown function for one that hides errors', () => {
    const made = worked({ A1: 1 }, { names: { Good: '=S!$A$1', Bad: '=_xll.PRICE(1)' } })
    expect(notCalculated(formulaIn(made, '=SUM(A1,Good)'), made.book, at(made, 'A1').sheet)).toEqual({
      unsupported: [],
      unknownNames: [],
    })
    const place = made.book.find('S!A1:A2')
    if (place !== undefined)
      made.book.putPart(place.sheet.id, 'tables', [
        {
          id: Schema.decodeUnknownSync(TableId)('b_1'),
          name: Schema.decodeUnknownSync(UserText)('Prices'),
          area: place.area,
          columns: [],
          headings: true,
          totals: false,
          firstColumn: false,
          lastColumn: false,
          rowStripes: false,
          columnStripes: false,
        },
      ])
    expect(notCalculated(formulaIn(made, '=SUM(prices)'), made.book, at(made, 'A1').sheet)).toEqual({
      unsupported: [],
      unknownNames: [],
    })
    expect(notCalculated(formulaIn(made, '=SUMM(A1)+Godo+Bad'), made.book, at(made, 'A1').sheet)).toMatchObject({
      unsupported: [expect.stringMatching(/SUMM/i), expect.stringMatching(/PRICE/i)],
      unknownNames: [expect.stringMatching(/godo/i)],
    })
    expect(
      ['=SUM(A1)*2', '=IFERROR(A1,0)', '=SUMM(A1)', '=LET(x,A1,x+1)', '=Bad'].map((f) =>
        passesErrorsOn(formulaIn(made, f), made.book, at(made, 'A1').sheet),
      ),
    ).toEqual([true, false, false, true, false])
  })
})
describe('names, other sheets and typed values', () => {
  it('N03 moves a name with relative references along with the cell that uses it', () => {
    const made = worked({ A1: 1, A2: 2, A3: 3, B2: '=Above', B3: '=Above' }, { names: { Above: '=S!XFD1048576' } })
    expect(made.values('B2', 'B3')).toEqual([1, 2])
  })
  it('N03 adds up the same cell on several sheets, and follows a change on each', () => {
    const made = new WorkedWorkbook({ sheets: { S: { A1: 1, B1: '=SUM(S:U!A1:A2)' }, T: { A1: 10 }, U: { A2: 100 } } })
    made.settle()
    expect(made.value('B1')).toBe(111)
    made.type({ 'T!A1': 20 })
    made.type({ 'U!A1': 1000 })
    expect(made.value('B1')).toBe(1121)
  })
  it('N23 counts a row that is added inside a range, and not one that is added above it', () => {
    const made = worked({ A2: 1, A3: 2, C1: '=SUM(A2:A3)' }),
      [sheet] = made.book.sheets,
      second = sheet?.rows.keyAt(2),
      third = sheet?.rows.keyAt(3)
    if (sheet === undefined || second === undefined || third === undefined) throw new Error('A sheet has rows')
    made.book.insertRows(sheet.id, third, [
      { first: Schema.decodeUnknownSync(RowKey)(2_000_000), count: Schema.decodeUnknownSync(RowKey)(1) },
    ])
    made.type({ A3: 40 })
    expect(made.value('C1')).toBe(43)
    made.book.insertRows(sheet.id, second, [
      { first: Schema.decodeUnknownSync(RowKey)(2_000_001), count: Schema.decodeUnknownSync(RowKey)(1) },
    ])
    made.type({ A2: 500 })
    expect(made.value('C1')).toBe(43)
  })
  it('N18 reads dates, percentages and currency typed as text', () => {
    expect(
      [
        '"1/2/2021"+0',
        '"2021-01-02"+0',
        '"50%"*2',
        '"$1,234.50"+0',
        '"(5)"+0',
        '"1e3"+0',
        '"12:00"+0',
        '"abc"+0',
        '""+0',
        '"13/13/2021"+0',
      ].map((f) => resultOfFormula(f)),
    ).toEqual([44_198, 44_198, 1, 1234.5, -5, 1000, 0.5, '#VALUE!', '#VALUE!', '#VALUE!'])
  })
  it('N08 keeps the digits that are shown when the workbook says so', () => {
    expect(worked({ A1: '=1/3', B1: '=A1*3' }, { calculation: { precisionAsShown: true } }).value('B1')).toBe(1)
  })
})
