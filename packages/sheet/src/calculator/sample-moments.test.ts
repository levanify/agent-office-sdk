import { expect, it } from 'vitest'
import { momentsExamples } from './moments-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares SKEW with rational centered samples [cap:FN-SKEW]', () => {
  for (const [formula, reference] of momentsExamples['SKEW']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.max(1, Math.abs(reference)) * 1e-12)
  }
})

it('N05 compares SKEW.P with rational centered samples [cap:FN-SKEW_P]', () => {
  for (const [formula, reference] of momentsExamples['SKEW.P']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.max(1, Math.abs(reference)) * 1e-12)
  }
})

it('N05 compares KURT with rational centered samples [cap:FN-KURT]', () => {
  for (const [formula, reference] of momentsExamples['KURT']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.max(1, Math.abs(reference)) * 1e-12)
  }
})

it('N05 checks moment boundaries and direct coercion [cap:FN-SKEW] [cap:FN-SKEW_P] [cap:FN-KURT]', () => {
  for (const name of ['SKEW', 'SKEW.P', 'KURT']) {
    expect(resultOfFormula(name + '()'), name).toBe('#VALUE!')
    expect(resultOfFormula(name + '(1,2)'), name).toBe('#DIV/0!')
    expect(resultOfFormula(name + '(3,3,3,3)'), name).toBe('#DIV/0!')
    expect(resultOfFormula(name + '(1,2,3,"x")'), name).toBe('#VALUE!')
    expect(resultOfFormula(name + '(1,2,3,NA())'), name).toBe('#N/A')
    const target = name === 'KURT' ? 4 : name === 'SKEW' ? 2 : 2 / Math.sqrt(3)
    expect(resultOfFormula(name + '(FALSE,"0",0,TRUE)'), name).toBeCloseTo(target, 12)
    expect(resultOfFormula(name + '({0,0,0,1,TRUE,"9"})'), name).toBeCloseTo(target, 12)
  }
  expect(resultOfFormula('KURT(1,2,3)')).toBe('#DIV/0!')
  expect(resultOfFormula('SKEW(1,2,3)')).toBe(0)
  expect(resultOfFormula('SKEW.P(1,2,3)')).toBe(0)
})

it('N12 updates sample shapes across a sparse column and downstream arithmetic [cap:FN-SKEW] [cap:FN-SKEW_P] [cap:FN-KURT]', () => {
  const book = worked({
    A1: 0, A2: false, A3: '9', A10: 0, A11: 0, A99999: 1,
    B1: '=SKEW(A:A)', C1: '=SKEW.P(A:A)', D1: '=KURT(A:A)', E1: '=B1+D1',
  })
  expect(book.values('B1', 'C1', 'D1', 'E1')).toEqual([expect.closeTo(2, 12), expect.closeTo(2 / Math.sqrt(3), 12), expect.closeTo(4, 12), expect.closeTo(6, 12)])
  book.type({ A99999: -1 })
  expect(book.values('B1', 'C1', 'D1', 'E1')).toEqual([expect.closeTo(-2, 12), expect.closeTo(-2 / Math.sqrt(3), 12), expect.closeTo(4, 12), expect.closeTo(2, 12)])
  book.type({ A10: '=NA()' })
  expect(book.values('B1', 'C1', 'D1', 'E1')).toEqual(Array(4).fill('#N/A'))
  book.type({ A10: undefined })
  expect(book.values('B1', 'C1', 'D1', 'E1')).toEqual([expect.closeTo(-Math.sqrt(3), 12), expect.closeTo(-1 / Math.sqrt(2), 12), '#DIV/0!', '#DIV/0!'])
})
