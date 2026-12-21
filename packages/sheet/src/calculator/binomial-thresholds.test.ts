import { expect, it } from 'vitest'
import { binomqExamples } from './binomq-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares BINOM.INV with the first count reaching an exact rational threshold [cap:FN-BINOM_INV]', () => {
  for (const [formula, reference] of binomqExamples['BINOM.INV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBe(reference)
  }
})

it('N05 compares CRITBINOM with the first count reaching an exact rational threshold [cap:FN-CRITBINOM]', () => {
  for (const [formula, reference] of binomqExamples['CRITBINOM']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBe(reference)
  }
})

it('N05 checks inverse binomial boundaries and exact comparisons [cap:FN-BINOM_INV] [cap:FN-CRITBINOM]', () => {
  for (const name of ['BINOM.INV', 'CRITBINOM']) {
    for (const args of ['(4,0.5)', '(4,0.5,0.25,1)', '("x",0.2,0.4)']) expect(resultOfFormula(name + args), name + args).toBe('#VALUE!')
    for (const args of ['(-1,0.5,0.5)', '(4,0,0.5)', '(4,1,0.5)', '(4,0.5,0)', '(4,0.5,1)', '(4,0.5,1.1)']) expect(resultOfFormula(name + args), name + args).toBe('#NUM!')
    expect(resultOfFormula(name + '(4,NA(),0.5)')).toBe('#N/A')
    expect(resultOfFormula(name + '(0,0.5,0.5)')).toBe(0)
    expect(resultOfFormula(name + '(4.9,"0.5",0.3125)')).toBe(1)
    expect(resultOfFormula(name + '(4,0.5,0.3125+1/2^54)')).toBe(2)
    expect(resultOfFormula(name + '(1000001,0.5,0.5)')).toBe(500000)
    expect(resultOfFormula(name + '(1E10,1E-10,0.5)')).toBe(1)
  }
})

it('N12 recalculates binomial thresholds at adjacent ranks [cap:FN-BINOM_INV] [cap:FN-CRITBINOM]', () => {
  const book = worked({ A1: 0.3125, A2: 0.312500000000001, B1: '=BINOM.INV(4,0.5,A1:A2)', C1: '=CRITBINOM(4,0.5,A1:A2)' })
  expect(book.values('B1', 'B2', 'C1', 'C2')).toEqual([1, 2, 1, 2])
  book.type({ A1: 0, A2: 0.99 })
  expect(book.values('B1', 'B2', 'C1', 'C2')).toEqual(['#NUM!', 4, '#NUM!', 4])
})
