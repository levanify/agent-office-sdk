import { expect, it } from 'vitest'
import { lifetimeExamples } from './lifetime-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 checks EXPON.DIST with independent decimal references [cap:FN-EXPON_DIST]', () => {
  for (const [formula, reference] of lifetimeExamples['EXPON.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks EXPONDIST with independent decimal references [cap:FN-EXPONDIST]', () => {
  for (const [formula, reference] of lifetimeExamples['EXPONDIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks WEIBULL.DIST with independent decimal references [cap:FN-WEIBULL_DIST]', () => {
  for (const [formula, reference] of lifetimeExamples['WEIBULL.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks WEIBULL with independent decimal references [cap:FN-WEIBULL]', () => {
  for (const [formula, reference] of lifetimeExamples['WEIBULL']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks distribution boundaries and propagated errors [cap:FN-EXPON_DIST] [cap:FN-EXPONDIST] [cap:FN-WEIBULL_DIST] [cap:FN-WEIBULL]', () => {
  for (const formula of ['EXPON.DIST(1,1)', 'EXPONDIST("x",2,TRUE)', 'WEIBULL.DIST(1,1,1)', 'WEIBULL(1,"x",1,TRUE)']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['EXPON.DIST(-1,1,TRUE)', 'EXPONDIST(1,0,FALSE)', 'WEIBULL.DIST(-1,2,1,TRUE)', 'WEIBULL(1,0,1,FALSE)', 'WEIBULL(1,1,0,TRUE)', 'WEIBULL.DIST(0,0.5,1,FALSE)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('EXPONDIST(A1,"3",FALSE)')).toBe(3)
  expect(resultOfFormula('WEIBULL(0,0.5,1,TRUE)')).toBe(0)
  expect(resultOfFormula('EXPON.DIST(0,1,NA())')).toBe('#N/A')
  expect(resultOfFormula('WEIBULL.DIST(NA(),1,1,TRUE)')).toBe('#N/A')
})

it('N12 preserves equivalent exponential and unit shape distributions after an array edit [cap:FN-EXPON_DIST] [cap:FN-EXPONDIST] [cap:FN-WEIBULL_DIST] [cap:FN-WEIBULL]', () => {
  const book = worked({
    A1: 0.5, A2: 1, B1: '=EXPON.DIST(A1:A2,0.5,TRUE)', C1: '=EXPONDIST(A1:A2,0.5,FALSE)',
    D1: '=WEIBULL.DIST(A1:A2,1,2,TRUE)', E1: '=WEIBULL(A1:A2,1,2,FALSE)',
  })
  expect(book.values('B2', 'C2', 'D2', 'E2')).toEqual([expect.closeTo(0.3934693402873666, 13), expect.closeTo(0.3032653298563167, 13), expect.closeTo(0.3934693402873666, 13), expect.closeTo(0.3032653298563167, 13)])
  book.type({ A1: -1, A2: 0 })
  expect(book.values('B1', 'C1', 'D1', 'E1')).toEqual(Array(4).fill('#NUM!'))
  expect(book.values('B2', 'C2', 'D2', 'E2')).toEqual([0, 0.5, 0, 0.5])
})
