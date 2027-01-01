import { expect, it } from 'vitest'
import { madeFile, opened, valueAt } from '../file/made-file.ts'
import { startCalculating } from './start-calculating.ts'
import { worked } from './worked-workbook.ts'

it('N10 starts a loop through a spill from the size and the numbers that the file keeps', () => {
  const cell = (at: string, value: number, formula = ''): string =>
      `<c r="${at}"${formula === '' ? '' : ' cm="1"'}>${formula}<v>${value}</v></c>`,
    opening = '<f t="array" ref="B1:B3">_xlfn.VSTACK($A$1,_xlfn.DROP(_xlfn.ANCHORARRAY($C$1),-1))</f>',
    closing = '<f t="array" ref="C1:C3">_xlfn.ANCHORARRAY($B$1)*1.1</f>',
    rows = [
      `<row r="1">${cell('A1', 100)}${cell('B1', 100, opening)}${cell('C1', 110, closing)}</row>`,
      `<row r="2">${cell('B2', 110)}${cell('C2', 121)}</row>`,
      `<row r="3">${cell('B3', 121)}${cell('C3', 133.1)}</row>`,
    ].join(''),
    book = opened(madeFile({ sheets: [{ rows }], workbook: { after: '<calcPr calcId="191029" iterate="1"/>' } }))
  startCalculating(book)
  const values = ['B1', 'B2', 'B3', 'C1', 'C2', 'C3'].map((a) => valueAt(book, a))
  for (const [i, wanted] of [100, 110, 121, 110, 121, 133.1].entries()) expect(values[i]).toBeCloseTo(wanted, 6)
})

it('N05 goes round until every entry of a list has settled, not only its first [cap:SH-32]', () => {
  const book = worked(
    { A1: 10, B1: '=VSTACK(1,INDEX(D1#,2))', D1: '=VSTACK(1,INDEX(B1#,2)*0.5+A1)' },
    { calculation: { loops: true } },
  )
  expect(book.value('B2')).toBeCloseTo(20, 2)
  book.type({ A1: 20 })
  expect(book.value('B2')).toBeCloseTo(40, 2)
})

it('N05 takes in a cell that joins the circle once another branch is chosen [cap:SH-32]', () => {
  const book = worked(
    { A1: 1, B1: '=C1*0.5+A1', C1: '=IF(B1>10,D1,B1)', D1: '=B1+2' },
    { calculation: { loops: true } },
  )
  expect(book.value('B1')).toBeCloseTo(2, 2)
  book.type({ A1: 10 })
  expect(book.value('B1')).toBeCloseTo(22, 2)
  expect(book.value('D1')).toBeCloseTo(24, 2)
  expect(book.calculator.loops()).toHaveLength(3)
})
