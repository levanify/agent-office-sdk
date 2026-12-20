import { expect, it } from 'vitest'
import { intervalExamples } from './interval-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 calculates MARGINOFERROR from independent confidence intervals [cap:FN-MARGINOFERROR]', () => {
  for (const [formula, reference] of intervalExamples.MARGINOFERROR) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
  expect(resultOfFormula('MARGINOFERROR({0,"x",TRUE,2},"0.5")')).toBeCloseTo(1, 13)
})

it('N05 compares ISBETWEEN with enumerated open and closed integer intervals [cap:FN-ISBETWEEN]', () => {
  for (const [formula, reference] of intervalExamples.ISBETWEEN) expect(resultOfFormula(formula), formula).toBe(reference)
  expect(resultOfFormula('ISBETWEEN("0.5",0.5,1,,FALSE)')).toBe(true)
  expect(resultOfFormula('ISBETWEEN(1,1,2,FALSE)')).toBe(false)
  expect(resultOfFormula('ISBETWEEN(2,1,2,1,0)')).toBe(false)
})

it('N05 checks interval boundaries for empty samples, invalid limits and bad arity [cap:FN-MARGINOFERROR] [cap:FN-ISBETWEEN]', () => {
  for (const formula of ['MARGINOFERROR({1,2})', 'MARGINOFERROR(1,2,3)', 'ISBETWEEN(1,2)', 'ISBETWEEN(1,2,3,4,5,6)', 'ISBETWEEN(1,2,3,"x")', 'MARGINOFERROR({1,2},"x")']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const args of ['({1,2},0)', '({1,2},1)', '({0,0},0.5)', '({-1E308,1E308},0.99)']) expect(resultOfFormula('MARGINOFERROR' + args), args).toBe('#NUM!')
  expect(resultOfFormula('MARGINOFERROR(5,0.8)')).toBe('#DIV/0!')
  expect(resultOfFormula('MARGINOFERROR(NA(),0.8)')).toBe('#N/A')
  expect(resultOfFormula('ISBETWEEN(1,1/0,2)')).toBe('#DIV/0!')
})

it('N12 recalculates spilled margins and endpoint membership after edits [cap:FN-MARGINOFERROR] [cap:FN-ISBETWEEN]', () => {
  const book = worked({ A1: 0, A2: 2, B1: 0.25, B2: 0.5, C1: '=MARGINOFERROR(A1:A3,B1:B2)', D1: '=ISBETWEEN(C1:C2,0,0.6)' })
  expect(book.values('C1', 'C2', 'D1', 'D2')).toEqual([expect.closeTo(0.4142135623730951, 13), expect.closeTo(1, 13), true, false])
  book.type({ A2: 1 })
  expect(book.values('C1', 'C2', 'D1', 'D2')).toEqual([expect.closeTo(0.20710678118654755, 13), expect.closeTo(0.5, 13), true, true])
  book.type({ B2: 1 })
  expect(book.values('C2', 'D2')).toEqual(['#NUM!', '#NUM!'])
})
