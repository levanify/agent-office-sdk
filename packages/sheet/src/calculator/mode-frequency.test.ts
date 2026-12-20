import { expect, it } from 'vitest'
import { modesExamples } from './modes-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 checks MODE.SNGL against sorted and counted samples [cap:FN-MODE_SNGL]', () => {
  for (const [formula, reference] of modesExamples['MODE.SNGL']) {
    const actual = resultOfFormula(formula)
    expect(actual, 'MODE.SNGL: ' + formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks MODE.MULT against sorted and counted samples [cap:FN-MODE_MULT]', () => {
  for (const [formula, reference] of modesExamples['MODE.MULT']) {
    const actual = resultOfFormula(formula)
    expect(actual, 'MODE.MULT: ' + formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks FREQUENCY against sorted and counted samples [cap:FN-FREQUENCY]', () => {
  for (const [formula, reference] of modesExamples['FREQUENCY']) {
    const actual = resultOfFormula(formula)
    expect(actual, 'FREQUENCY: ' + formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks TRIMMEAN against sorted and counted samples [cap:FN-TRIMMEAN]', () => {
  for (const [formula, reference] of modesExamples['TRIMMEAN']) {
    const actual = resultOfFormula(formula)
    expect(actual, 'TRIMMEAN: ' + formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 averages even median observations without overflow [cap:FN-MEDIAN]', () => {
  expect(resultOfFormula('MEDIAN(1E308,1E308)'), 'MEDIAN').toBe(1E308)
  expect(resultOfFormula('MEDIAN(-1E308,1E308)')).toBe(0)
})

it('N05 checks duplicate and trimming boundaries [cap:FN-MODE_SNGL] [cap:FN-MODE_MULT] [cap:FN-FREQUENCY] [cap:FN-TRIMMEAN]', () => {
  for (const formula of ['MODE.SNGL()', 'MODE.MULT()', 'FREQUENCY({1,2})', 'TRIMMEAN({1,2})']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['MODE.SNGL({1,2,3})', 'MODE.MULT({1,2,3})', 'MODE.MULT(1,NA())', 'FREQUENCY(NA(),{1,2})', 'TRIMMEAN(NA(),0.5)']) expect(resultOfFormula(formula), formula).toBe('#N/A')
  for (const formula of ['TRIMMEAN({1,2},-0.1)', 'TRIMMEAN({1,2},1.1)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('TRIMMEAN({1,2},1)')).toBe('#DIV/0!')
  expect(resultOfFormula('TRIMMEAN({1,2,8},1)')).toBe(2)
  expect(resultOfFormula('TRIMMEAN({1E308,1E308},0)')).toBe(1E308)
  expect(resultOfFormula('TRIMMEAN({-1E308,1E308},0)')).toBe(0)
  expect(resultOfFormula('FREQUENCY({1,2,3},A1:A2)')).toBe(3)
  expect(resultOfFormula('MODE.SNGL("2",2,3)')).toBe(2)
})

it('N12 spills tied modes and right-closed bins across blockers and shrinking inputs [cap:FN-MODE_SNGL] [cap:FN-MODE_MULT] [cap:FN-FREQUENCY] [cap:FN-TRIMMEAN]', () => {
  const book = worked({
    A1: 3, A2: 2, A3: 3, A4: 2, A5: 'skip', A6: true, B1: 2, B2: 3,
    C1: '=MODE.MULT(A1:A7)', D1: '=FREQUENCY(A1:A7,B1:B2)', E1: '=MODE.SNGL(A1:A7)',
    E2: '=TRIMMEAN(A1:A7,0.5)', E3: '=SUM(C1#)', E4: '=SUM(D1#)',
  })
  expect(book.values('C1', 'C2', 'D1', 'D2', 'D3', 'E1', 'E2', 'E3', 'E4')).toEqual([3, 2, 2, 2, 0, 3, 2.5, 5, 4])
  book.type({ C2: 8, D2: 7 })
  expect(book.values('C1', 'C2', 'D1', 'D2')).toEqual(['#SPILL!', 8, '#SPILL!', 7])
  book.type({ C2: undefined, D2: undefined })
  expect(book.values('C1', 'C2', 'D1', 'D2', 'D3')).toEqual([3, 2, 2, 2, 0])
  book.type({ A4: 4, B2: undefined })
  expect(book.values('C1', 'C2', 'D1', 'D2', 'D3', 'E1', 'E2', 'E3', 'E4')).toEqual([3, null, 1, 3, null, 3, 3, 3, 4])
  book.type({ A7: '=1/0' })
  expect(book.values('C1', 'D1', 'E1', 'E2')).toEqual(Array(4).fill('#DIV/0!'))
})

it('N12 retains bin order and assigns duplicate bounds to their first occurrence [cap:FN-FREQUENCY]', () => {
  const book = worked({ A1: '=FREQUENCY({0,1,2,3,4,5},{4,1,4,2})', B1: '=FREQUENCY(D1:D4,{1,2})' })
  expect(book.values('A1', 'A2', 'A3', 'A4', 'A5')).toEqual([2, 2, 0, 1, 1])
  expect(book.values('B1', 'B2', 'B3')).toEqual([0, 0, 0])
})
