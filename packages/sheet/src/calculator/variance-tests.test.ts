import { expect, it } from 'vitest'
import { ftestExamples } from './ftest-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares F.TEST with two-sided probabilities from rational samples [cap:FN-F_TEST]', () => {
  for (const [formula, reference] of ftestExamples['F.TEST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares FTEST with two-sided probabilities from rational samples [cap:FN-FTEST]', () => {
  for (const [formula, reference] of ftestExamples['FTEST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 checks independent sample boundaries, missing values and zero variance [cap:FN-F_TEST] [cap:FN-FTEST]', () => {
  for (const name of ['F.TEST', 'FTEST']) {
    for (const args of ['(1)', '(1,2,3)']) expect(resultOfFormula(name + args), name + args).toBe('#VALUE!')
    for (const args of ['({1,2},{0,0})', '(A1:A2,{1,2})', '({1,TRUE,"9"},{1,2})', '({1,2},1)']) expect(resultOfFormula(name + args), name + args).toBe('#DIV/0!')
    expect(resultOfFormula(name + '({1,2},NA())')).toBe('#N/A')
    expect(resultOfFormula(name + '({0,TRUE,1,"4",2},{0;2;4})')).toBeCloseTo(0.4, 13)
  }
})

it('N12 rechecks independent sample sizes as an input spill shrinks [cap:FN-F_TEST] [cap:FN-FTEST]', () => {
  const book = worked({ A1: 5, B1: '=SEQUENCE(A1,1,0)', C1: 2, C3: 4, C4: false, C5: '8', C10: 6, D1: '=F.TEST(B1#,C1:C10)', E1: '=FTEST(C1:C10,B1#)' })
  expect(book.values('D1', 'E1')).toEqual([expect.closeTo(0.6172839506172839, 13), expect.closeTo(0.6172839506172839, 13)])
  book.type({ A1: 3 })
  expect(book.values('D1', 'E1')).toEqual([expect.closeTo(0.4, 13), expect.closeTo(0.4, 13)])
  book.type({ C3: '=NA()' })
  expect(book.values('D1', 'E1')).toEqual(['#N/A', '#N/A'])
  book.type({ C3: 4, A1: 1 })
  expect(book.values('D1', 'E1')).toEqual(['#DIV/0!', '#DIV/0!'])
})
