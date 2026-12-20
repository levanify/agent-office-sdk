import { expect, it } from 'vitest'
import { ttestExamples } from './ttest-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares T.TEST with independent integrals for paired, pooled and Welch samples [cap:FN-T_TEST]', () => {
  for (const [formula, reference] of ttestExamples['T.TEST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares TTEST with independent integrals for paired, pooled and Welch samples [cap:FN-TTEST]', () => {
  for (const [formula, reference] of ttestExamples['TTEST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 checks t-test boundaries, pairing and fractional selectors [cap:FN-T_TEST] [cap:FN-TTEST]', () => {
  for (const name of ['T.TEST', 'TTEST']) {
    for (const args of ['(1,2,3)', '(1,2,3,4,5)', '({1,2},{1,2},"x",1)']) expect(resultOfFormula(name + args), name + args).toBe('#VALUE!')
    for (const args of ['({1,2},{3,4},0,1)', '({1,2},{3,4},3,2)', '({1,2},{3,4},1,4)']) expect(resultOfFormula(name + args), name + args).toBe('#NUM!')
    for (const args of ['({1,2},{3,4},1,1)', '(1,{1,2},1,2)', '({2,2},{1,1},2,3)']) expect(resultOfFormula(name + args), name + args).toBe('#DIV/0!')
    expect(resultOfFormula(name + '({1,2},{1,2,3},1,1)')).toBe('#N/A')
    expect(resultOfFormula(name + '({1,2},NA(),2,2)')).toBe('#N/A')
    expect(resultOfFormula(name + '({1,TRUE,2,7},{2,3,4,"x"},2.9,1.8)')).toBeCloseTo(0.20483276469913347, 13)
    expect(resultOfFormula(name + '({1,TRUE,2},{2,4,"x",TRUE},1,2)')).toBeCloseTo(0.15587639919415738, 13)
  }
})

it('N12 updates one and two tails when paired errors appear and clear [cap:FN-T_TEST] [cap:FN-TTEST]', () => {
  const book = worked({ A1: 1, A2: 2, B1: 2, B2: 4, C1: 1, C2: 2, D1: '=T.TEST(A1:A2,B1:B2,C1:C2,1)', E1: '=TTEST(A1:A2,B1:B2,C1:C2,3)' })
  expect(book.values('D1', 'D2', 'E1', 'E2')).toEqual([expect.closeTo(0.10241638234956674, 13), expect.closeTo(0.20483276469913347, 13), expect.closeTo(0.1749427963854702, 13), expect.closeTo(0.3498855927709404, 13)])
  book.type({ B2: '=NA()' })
  expect(book.values('D1', 'D2', 'E1', 'E2')).toEqual(Array(4).fill('#N/A'))
  book.type({ B2: 1 })
  expect(book.values('D1', 'D2', 'E1', 'E2')).toEqual([0.5, 1, 0.5, 1])
})
