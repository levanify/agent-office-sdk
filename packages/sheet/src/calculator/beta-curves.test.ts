import { expect, it } from 'vitest'
import { betaExamples } from './beta-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares BETA.DIST with finite binomial sums and analytic beta references [cap:FN-BETA_DIST]', () => {
  for (const [formula, reference] of betaExamples['BETA.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares BETADIST with finite binomial sums and analytic beta references [cap:FN-BETADIST]', () => {
  for (const [formula, reference] of betaExamples['BETADIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})


it('N05 checks beta curve boundaries and custom intervals [cap:FN-BETA_DIST] [cap:FN-BETADIST]', () => {
  for (const formula of ['BETA.DIST(0.5,1,2)', 'BETADIST(1,2)', 'BETADIST("x",1,1)', 'BETA.DIST(0.5,1,2,"x")']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['BETADIST(-1,1,1)', 'BETADIST(2,1,1)', 'BETA.DIST(1,1,1,TRUE,1,1)', 'BETADIST(1,1,1,2,1)', 'BETA.DIST(0,0,1,TRUE)', 'BETADIST(0.5,1,-1)', 'BETA.DIST(0,0.5,1,FALSE)', 'BETA.DIST(1,1,0.5,FALSE)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('BETADIST(0.5,1,NA())')).toBe('#N/A')
  expect(resultOfFormula('BETA.DIST(1,1,4,FALSE,1,3)')).toBe(2)
  expect(resultOfFormula('BETA.DIST(3,4,1,FALSE,1,3)')).toBe(2)
  expect(resultOfFormula('BETA.DIST(2,2,3,FALSE,1,3)')).toBeCloseTo(0.75, 13)
  expect(resultOfFormula('BETADIST("2",2,3,1,3)')).toBeCloseTo(0.6875, 13)
  expect(resultOfFormula('BETADIST(1,2,3,,2)')).toBeCloseTo(0.6875, 13)
  expect(resultOfFormula('BETA.DIST(0,2,3,TRUE,-1E308,1E308)')).toBeCloseTo(0.6875, 13)
  expect(resultOfFormula('BETA.DIST(0,2,3,FALSE,-1E308,1E308)*1E308')).toBeCloseTo(0.75, 12)
  expect(resultOfFormula('BETADIST(0.5,1E8,1E8)')).toBe(0.5)
})

it('N12 recalculates beta curves across endpoints and invalid bounds [cap:FN-BETA_DIST] [cap:FN-BETADIST]', () => {
  const book = worked({ A1: 0, A2: 1, B1: '=BETA.DIST(A1:A2,2,3,FALSE)', C1: '=BETADIST(A1:A2,2,3)' })
  expect(book.values('B1', 'B2', 'C1', 'C2')).toEqual([0, 0, 0, 1])
  book.type({ A1: 0.25, A2: 0.5 })
  expect(book.values('B1', 'B2', 'C1', 'C2')).toEqual([expect.closeTo(1.6875, 13), expect.closeTo(1.5, 13), expect.closeTo(0.26171875, 13), expect.closeTo(0.6875, 13)])
  book.type({ A1: 1.25, A2: -1 })
  expect(book.values('B1', 'B2', 'C1', 'C2')).toEqual(Array(4).fill('#NUM!'))
})
