import { expect, it } from 'vitest'
import { fquantileExamples } from './fquantile-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares F.INV with independent variance ratio quantiles [cap:FN-F_INV]', () => {
  for (const [formula, reference] of fquantileExamples['F.INV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares F.INV.RT with independent variance ratio quantiles [cap:FN-F_INV_RT]', () => {
  for (const [formula, reference] of fquantileExamples['F.INV.RT']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares FINV with independent variance ratio quantiles [cap:FN-FINV]', () => {
  for (const [formula, reference] of fquantileExamples['FINV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 checks inverse F boundaries, truncation and reciprocity [cap:FN-F_INV] [cap:FN-F_INV_RT] [cap:FN-FINV]', () => {
  for (const formula of ['F.INV(0.5,2)', 'FINV(0.5,2,2,TRUE)', 'F.INV.RT(1,"x",2)']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['F.INV(-1,2,2)', 'FINV(-1,2,2)', 'F.INV.RT(0.5,0,2)', 'F.INV(0.5,2,0.9)', 'F.INV(1,1,3)', 'FINV(0,1,3)', 'F.INV.RT(0,1,3)', 'F.INV.RT(0.5,1,1E10)', 'FINV(1E-200,2,1)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('F.INV(NA(),2,2)')).toBe('#N/A')
  expect(resultOfFormula('F.INV(0,2,3)')).toBe(0)
  expect(resultOfFormula('FINV(1,3,2)')).toBe(0)
  expect(resultOfFormula('F.INV.RT("0.25",2.9,2.1)')).toBeCloseTo(3, 13)
  expect(resultOfFormula('F.INV(1E-40,3,7)*F.INV.RT(1E-40,7,3)')).toBeCloseTo(1, 12)
  expect(resultOfFormula('FINV(1E-40,7,3)*F.INV(1E-40,3,7)')).toBeCloseTo(1, 12)
})

it('N12 handles opposite endpoints of inverse F tails across rank arrays [cap:FN-F_INV] [cap:FN-F_INV_RT] [cap:FN-FINV]', () => {
  const book = worked({ A1: 0, A2: 1, B1: '=F.INV(A1:A2,2,2)', C1: '=F.INV.RT(A1:A2,2,2)', D1: '=FINV(A1:A2,2,2)' })
  expect(book.values('B1', 'C1', 'D1', 'B2', 'C2', 'D2')).toEqual([0, '#NUM!', '#NUM!', '#NUM!', 0, 0])
  book.type({ A1: 0.25, A2: 0.75 })
  expect(book.values('B1', 'C1', 'D1')).toEqual([expect.closeTo(1 / 3, 13), expect.closeTo(3, 13), expect.closeTo(3, 13)])
  expect(book.values('B2', 'C2', 'D2')).toEqual([expect.closeTo(3, 13), expect.closeTo(1 / 3, 13), expect.closeTo(1 / 3, 13)])
})
