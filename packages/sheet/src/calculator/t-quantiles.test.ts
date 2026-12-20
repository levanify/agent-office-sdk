import { expect, it } from 'vitest'
import { tquantileExamples } from './tquantile-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares T.INV with independent Student t quantile references [cap:FN-T_INV]', () => {
  for (const [formula, reference] of tquantileExamples['T.INV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares T.INV.2T with independent Student t quantile references [cap:FN-T_INV_2T]', () => {
  for (const [formula, reference] of tquantileExamples['T.INV.2T']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares TINV with independent Student t quantile references [cap:FN-TINV]', () => {
  for (const [formula, reference] of tquantileExamples['TINV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares CONFIDENCE.T with independent Student t quantile references [cap:FN-CONFIDENCE_T]', () => {
  for (const [formula, reference] of tquantileExamples['CONFIDENCE.T']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks Student t quantile boundaries, sample sizes and opposing scales [cap:FN-T_INV] [cap:FN-T_INV_2T] [cap:FN-TINV] [cap:FN-CONFIDENCE_T]', () => {
  for (const formula of ['T.INV(0.5)', 'TINV(0.5,1,2)', 'T.INV.2T("x",2)', 'CONFIDENCE.T(0.5,1)']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['T.INV(1,2)', 'T.INV(0,1)', 'T.INV.2T(0,1)', 'TINV(1.1,2)', 'TINV(0.5,0.9)', 'CONFIDENCE.T(0,1,5)', 'CONFIDENCE.T(1,1,5)', 'CONFIDENCE.T(0.5,0,2)', 'CONFIDENCE.T(0.5,1,0)', 'CONFIDENCE.T(0.01,1E308,2)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('T.INV(NA(),2)')).toBe('#N/A')
  expect(resultOfFormula('TINV("0.5",1.9)')).toBeCloseTo(1, 13)
  expect(resultOfFormula('CONFIDENCE.T(0.5,2,1.9)')).toBe('#DIV/0!')
  expect(resultOfFormula('CONFIDENCE.T(0.5,2,2.9)')).toBeCloseTo(Math.sqrt(2), 13)
  expect(resultOfFormula('CONFIDENCE.T(1E-300,1E-300,2)')).toBeCloseTo(Math.sqrt(2) / Math.PI, 12)
})

it('N12 recalculates critical values and confidence widths at rank endpoints [cap:FN-T_INV] [cap:FN-T_INV_2T] [cap:FN-TINV] [cap:FN-CONFIDENCE_T]', () => {
  const book = worked({ A1: 0.5, A2: 1, B1: '=T.INV(A1:A2,1)', C1: '=T.INV.2T(A1:A2,1)', D1: '=TINV(A1:A2,1)', E1: '=CONFIDENCE.T(A1:A2,2,2)' })
  expect(book.values('B1', 'C1', 'D1', 'E1')).toEqual([0, expect.closeTo(1, 13), expect.closeTo(1, 13), expect.closeTo(Math.sqrt(2), 13)])
  expect(book.values('B2', 'C2', 'D2', 'E2')).toEqual(['#NUM!', 0, 0, '#NUM!'])
  book.type({ A1: 0, A2: 0.25 })
  expect(book.values('B1', 'C1', 'D1', 'E1')).toEqual(Array(4).fill('#NUM!'))
  expect(book.value('B2')).toBeCloseTo(-1, 13)
})
