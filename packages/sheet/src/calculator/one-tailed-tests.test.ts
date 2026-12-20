import { expect, it } from 'vitest'
import { zscoreExamples } from './zscore-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares Z.TEST with normal tails from rational means [cap:FN-Z_TEST]', () => {
  for (const [formula, reference] of zscoreExamples['Z.TEST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares ZTEST with normal tails from rational means [cap:FN-ZTEST]', () => {
  for (const [formula, reference] of zscoreExamples['ZTEST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 checks sample and sigma boundaries [cap:FN-Z_TEST] [cap:FN-ZTEST]', () => {
  for (const name of ['Z.TEST', 'ZTEST']) {
    for (const args of ['(1)', '(1,2,3,4)', '({1,2},"x")', '({1,2},2,"x")']) expect(resultOfFormula(name + args), name + args).toBe('#VALUE!')
    for (const args of ['(1,2)', '({1,1,1},1)', '({1,2},1,0)']) expect(resultOfFormula(name + args), name + args).toBe('#DIV/0!')
    expect(resultOfFormula(name + '({1,2},1,-1)')).toBe('#NUM!')
    expect(resultOfFormula(name + '(A1:A2,2)')).toBe('#N/A')
    expect(resultOfFormula(name + '({TRUE,"9"},2,1)')).toBe('#N/A')
    expect(resultOfFormula(name + '({1,2},NA(),1)')).toBe('#N/A')
    expect(resultOfFormula(name + '({0,"3",TRUE,2},"1","2")')).toBe(0.5)
    expect(resultOfFormula(name + '({1,2,3},2,)')).toBe(0.5)
  }
})

it('N12 updates one-tailed tests when hypotheses spill across a sparse sample [cap:FN-Z_TEST] [cap:FN-ZTEST]', () => {
  const book = worked({
    A1: 0, A2: false, A3: '9', A10: 1, A11: 2, A99999: 3,
    B1: 0.5, B2: 1.5, C1: '=Z.TEST(A:A,B1:B2)', D1: '=ZTEST(A:A,B1:B2,{2;1})',
  })
  expect(book.values('C1', 'C2', 'D1', 'D2')).toEqual([expect.closeTo(0.06066763, 8), 0.5, expect.closeTo(0.15865525, 8), 0.5])
  book.type({ B1: 0.25 })
  expect(book.values('C1', 'C2', 'D1', 'D2')).toEqual([expect.closeTo(0.02640376, 8), 0.5, expect.closeTo(0.10564977, 8), 0.5])
  book.type({ A10: '=1/0' })
  expect(book.values('C1', 'C2', 'D1', 'D2')).toEqual(Array(4).fill('#DIV/0!'))
  book.type({ A10: 1, A99999: 1 })
  expect(book.values('C2', 'D2')).toEqual([expect.closeTo(0.88966432, 8), expect.closeTo(0.84134475, 8)])
})
