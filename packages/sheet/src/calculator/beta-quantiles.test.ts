import { expect, it } from 'vitest'
import { betaqExamples } from './betaq-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares BETA.INV with polynomial roots and analytic quantiles [cap:FN-BETA_INV]', () => {
  for (const [formula, reference] of betaqExamples['BETA.INV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares BETAINV with polynomial roots and analytic quantiles [cap:FN-BETAINV]', () => {
  for (const [formula, reference] of betaqExamples['BETAINV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 checks inverse beta boundaries, subnormal distances and scaled intervals [cap:FN-BETA_INV] [cap:FN-BETAINV]', () => {
  for (const name of ['BETA.INV', 'BETAINV']) {
    for (const args of ['(0.5,1)', '(0.5,1,1,1,2,3)', '("x",1,1)']) expect(resultOfFormula(name + args), name + args).toBe('#VALUE!')
    for (const args of ['(0,1,1)', '(1.1,1,1)', '(0.5,0,1)', '(0.5,1,-1)', '(0.5,2,3,1,1)', '(0.5,2,3,1,0)']) expect(resultOfFormula(name + args), name + args).toBe('#NUM!')
    expect(resultOfFormula(name + '(NA(),1,1)')).toBe('#N/A')
    expect(resultOfFormula(name + '(1,2,3,-4,8)')).toBe(8)
    expect(resultOfFormula(name + '(0.5,3,3,-1E308,1E308)')).toBe(0)
    expect(resultOfFormula(name + '("0.6875",2,3,1,3)')).toBeCloseTo(2, 13)
    expect(resultOfFormula(name + '(0.6875,2,3,,4)')).toBeCloseTo(2, 13)
    expect(resultOfFormula(name + '(1E-200,0.5,1,0,1E200)*1E200')).toBeCloseTo(1, 11)
    expect(resultOfFormula(name + '(0.999999999999999,1,2,-1E15,0)')).toBeCloseTo(-31622776.60168379, 5)
  }
})

it('N12 recalculates beta quantiles over a changing probability column [cap:FN-BETA_INV] [cap:FN-BETAINV]', () => {
  const book = worked({ A1: 0.25, A2: 1, B1: '=BETA.INV(A1:A2,2,1)', C1: '=BETAINV(A1:A2,2,1,1,3)' })
  expect(book.values('B1', 'B2', 'C1', 'C2')).toEqual([expect.closeTo(0.5, 13), 1, expect.closeTo(2, 13), 3])
  book.type({ A1: 0, A2: 0.0625 })
  expect(book.values('B1', 'B2', 'C1', 'C2')).toEqual(['#NUM!', expect.closeTo(0.25, 13), '#NUM!', expect.closeTo(1.5, 13)])
})
