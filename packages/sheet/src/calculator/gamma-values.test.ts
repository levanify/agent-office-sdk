import { expect, it } from 'vitest'
import { gammaExamples } from './gamma-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares GAMMA with independent real gamma references [cap:FN-GAMMA]', () => {
  for (const [formula, reference] of gammaExamples['GAMMA']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares GAMMALN with independent real gamma references [cap:FN-GAMMALN]', () => {
  for (const [formula, reference] of gammaExamples['GAMMALN']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares GAMMALN.PRECISE with independent real gamma references [cap:FN-GAMMALN_PRECISE]', () => {
  for (const [formula, reference] of gammaExamples['GAMMALN.PRECISE']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks gamma boundaries, poles and factorials [cap:FN-GAMMA] [cap:FN-GAMMALN] [cap:FN-GAMMALN_PRECISE]', () => {
  for (const name of ['GAMMA', 'GAMMALN', 'GAMMALN.PRECISE']) {
    for (const args of ['', '1,2', '"bad"']) expect(resultOfFormula(name + '(' + args + ')')).toBe('#VALUE!')
    for (const args of ['0', '-1', '-123', 'A1', '1E308']) expect(resultOfFormula(name + '(' + args + ')')).toBe('#NUM!')
    expect(resultOfFormula(name + '(NA())')).toBe('#N/A')
    expect(resultOfFormula(name + '(TRUE)')).toBe(name === 'GAMMA' ? 1 : 0)
    expect(resultOfFormula(name + '("2")')).toBe(name === 'GAMMA' ? 1 : 0)
  }
  for (const number of [1, 2, 3, 15, 35, 50, 120, 171]) expect(resultOfFormula('GAMMA(' + number + ')')).toBe(resultOfFormula('FACT(' + (number - 1) + ')'))
  expect(resultOfFormula('GAMMA(172)')).toBe('#NUM!')
  expect(resultOfFormula('GAMMA(171.75)')).toBe('#NUM!')
  expect(resultOfFormula('GAMMALN(-0.5)')).toBe('#NUM!')
  expect(resultOfFormula('GAMMALN.PRECISE(-0.5)')).toBe('#NUM!')
})

it('N12 recalculates gamma arrays through a pole [cap:FN-GAMMA] [cap:FN-GAMMALN] [cap:FN-GAMMALN_PRECISE]', () => {
  const book = worked({ A1: 0.5, A2: 2, B1: '=GAMMA(A1:A2)', C1: '=GAMMALN(A1:A2)', D1: '=GAMMALN.PRECISE(A1:A2)' })
  expect(book.values('B1', 'C1', 'D1')).toEqual([expect.closeTo(Math.sqrt(Math.PI), 13), expect.closeTo(0.5723649429247001, 13), expect.closeTo(0.5723649429247001, 13)])
  book.type({ A1: 0, A2: -0.5 })
  expect(book.values('B1', 'C1', 'D1', 'B2', 'C2', 'D2')).toEqual(['#NUM!', '#NUM!', '#NUM!', expect.closeTo(-2 * Math.sqrt(Math.PI), 13), '#NUM!', '#NUM!'])
  book.type({ A1: 2, A2: 1 })
  expect(book.values('B1', 'C1', 'D1', 'B2', 'C2', 'D2')).toEqual([1, 0, 0, 1, 0, 0])
})
