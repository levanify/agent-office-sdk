import { expect, it } from 'vitest'
import { quantileExamples } from './quantile-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares GAMMA.INV with independent inverse probability references [cap:FN-GAMMA_INV]', () => {
  for (const [formula, reference] of quantileExamples['GAMMA.INV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares GAMMAINV with independent inverse probability references [cap:FN-GAMMAINV]', () => {
  for (const [formula, reference] of quantileExamples['GAMMAINV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares CHISQ.INV with independent inverse probability references [cap:FN-CHISQ_INV]', () => {
  for (const [formula, reference] of quantileExamples['CHISQ.INV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares CHISQ.INV.RT with independent inverse probability references [cap:FN-CHISQ_INV_RT]', () => {
  for (const [formula, reference] of quantileExamples['CHISQ.INV.RT']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares CHIINV with independent inverse probability references [cap:FN-CHIINV]', () => {
  for (const [formula, reference] of quantileExamples['CHIINV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks inverse gamma and chi-square boundaries [cap:FN-GAMMA_INV] [cap:FN-GAMMAINV] [cap:FN-CHISQ_INV] [cap:FN-CHISQ_INV_RT] [cap:FN-CHIINV]', () => {
  for (const formula of ['GAMMA.INV(1,2)', 'GAMMAINV("x",1,1)', 'CHISQ.INV(1)', 'CHISQ.INV.RT(0.5,"x")', 'CHIINV(0.5,1,2)']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['GAMMA.INV(1,1,1)', 'GAMMAINV(-0.5,1,1)', 'GAMMAINV(0.5,-1,1)', 'GAMMA.INV(0.5,1,0)', 'CHISQ.INV(0.5,0)', 'CHISQ.INV(1,2)', 'CHISQ.INV.RT(0,2)', 'CHIINV(1.01,2)', 'CHIINV(0.5,10000000001)', 'GAMMA.INV(0.9,2,1E308)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('GAMMAINV(0,2,4)')).toBe(0)
  expect(resultOfFormula('CHISQ.INV(A1,2)')).toBe(0)
  expect(resultOfFormula('CHISQ.INV.RT(1,2)')).toBe(0)
  expect(resultOfFormula('CHIINV(1,2)')).toBe(0)
  expect(resultOfFormula('CHIINV("0.5",2.9)')).toBeCloseTo(1.3862943611198906, 12)
  expect(resultOfFormula('GAMMA.INV(NA(),2,3)')).toBe('#N/A')
  expect(resultOfFormula('GAMMA.INV(1E-200,0.5,1E200)*1E200')).toBeCloseTo(Math.PI / 4, 11)
  expect(resultOfFormula('GAMMA.INV(0.5,1E100,1E-100)')).toBeCloseTo(1, 12)
})

it('N12 updates inverse gamma and chi-square arrays across probability endpoints [cap:FN-GAMMA_INV] [cap:FN-GAMMAINV] [cap:FN-CHISQ_INV] [cap:FN-CHISQ_INV_RT] [cap:FN-CHIINV]', () => {
  const book = worked({
    A1: 0.5, A2: 0.25, B1: '=GAMMA.INV(A1:A2,1,2)', C1: '=GAMMAINV(A1:A2,1,2)',
    D1: '=CHISQ.INV(A1:A2,2)', E1: '=CHISQ.INV.RT(A1:A2,2)', F1: '=CHIINV(A1:A2,2)',
  })
  expect(book.values('B1', 'C1', 'D1', 'E1', 'F1')).toEqual(Array(5).fill(expect.closeTo(1.3862943611198906, 12)))
  book.type({ A1: 0, A2: 1 })
  expect(book.values('B1', 'C1', 'D1', 'E1', 'F1')).toEqual([0, 0, 0, '#NUM!', '#NUM!'])
  expect(book.values('B2', 'C2', 'D2', 'E2', 'F2')).toEqual(['#NUM!', '#NUM!', '#NUM!', 0, 0])
})
