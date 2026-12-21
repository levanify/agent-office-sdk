import { expect, it } from 'vitest'
import { fitExamples } from './fit-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares CHISQ.TEST with upper tails of rational count differences [cap:FN-CHISQ_TEST]', () => {
  for (const [formula, reference] of fitExamples['CHISQ.TEST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares CHITEST with upper tails of rational count differences [cap:FN-CHITEST]', () => {
  for (const [formula, reference] of fitExamples['CHITEST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})


it('N05 checks independence table boundaries and paired entries [cap:FN-CHISQ_TEST] [cap:FN-CHITEST]', () => {
  for (const name of ['CHISQ.TEST', 'CHITEST']) {
    for (const args of ['(1)', '(1,2,3)']) expect(resultOfFormula(name + args), name + args).toBe('#VALUE!')
    for (const args of ['(1,2)', '({1,2},{1,2,3})', '({1,2},{1;2})', '(A1:A3,B1:B3)', '({TRUE,2},{1,"x"})']) expect(resultOfFormula(name + args), name + args).toBe('#N/A')
    expect(resultOfFormula(name + '({1,2},{1,0})')).toBe('#DIV/0!')
    expect(resultOfFormula(name + '({1,2},{1,-1})')).toBe('#NUM!')
    expect(resultOfFormula(name + '({1,2},NA())')).toBe('#N/A')
    expect(resultOfFormula(name + '({1,2},{1,2})')).toBe(1)
    expect(resultOfFormula(name + '({1,TRUE,3},{2,2,2})')).toBeCloseTo(0.6065306597126334, 13)
    expect(resultOfFormula(name + '({1E250,2},{1,2})')).toBe(0)
  }
})

it('N02 matches a fresh table calculation after observed and expected cell edits [cap:FN-CHISQ_TEST] [cap:FN-CHITEST]', () => {
  const cells = {
    A1: 1, B1: 2, A2: 3, B2: 4, D1: 1, E1: 2, D2: 3, E2: 4,
    G1: '=CHISQ.TEST(A1:B2,D1:E2)', H1: '=CHITEST(A1:B2,D1:E2)',
  }
  const book = worked(cells)
  expect(book.values('G1', 'H1')).toEqual([1, 1])
  for (const [observed, expected, answer] of [[2, 4, 0.317310507862914], [2, 0, '#DIV/0!'], [2, '=1/0', '#DIV/0!'], [2, 4, 0.317310507862914], [1, 4, 1]] as const) {
    const update = { A1: observed, E2: expected }
    book.type(update)
    for (const cell of ['G1', 'H1']) {
      if (typeof answer === 'number') expect(book.value(cell)).toBeCloseTo(answer, 13)
      else expect(book.value(cell)).toBe(answer)
    }
    expect(book.values('G1', 'H1')).toEqual(worked({ ...cells, ...update }).values('G1', 'H1'))
  }
})
