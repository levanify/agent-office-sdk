import { expect, it } from 'vitest'
import { gaussianExamples } from './gaussian-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 preserves ERF near zero and in the tails [cap:FN-ERF]', () => {
  for (const [formula, reference] of gaussianExamples['ERF']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.max(Number.MIN_VALUE, Math.abs(reference) * 1e-12))
  }
})

it('N05 preserves ERFC near zero and in the tails [cap:FN-ERFC]', () => {
  for (const [formula, reference] of gaussianExamples['ERFC']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.max(Number.MIN_VALUE, Math.abs(reference) * 1e-12))
  }
})

it('N05 preserves ERF.PRECISE near zero and in the tails [cap:FN-ERF_PRECISE]', () => {
  for (const [formula, reference] of gaussianExamples['ERF.PRECISE']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.max(Number.MIN_VALUE, Math.abs(reference) * 1e-12))
  }
})

it('N05 preserves ERFC.PRECISE near zero and in the tails [cap:FN-ERFC_PRECISE]', () => {
  for (const [formula, reference] of gaussianExamples['ERFC.PRECISE']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.max(Number.MIN_VALUE, Math.abs(reference) * 1e-12))
  }
})

it('N05 checks Gaussian argument boundaries [cap:FN-ERF] [cap:FN-ERFC] [cap:FN-ERF_PRECISE] [cap:FN-ERFC_PRECISE]', () => {
  for (const name of ['ERF', 'ERFC', 'ERF.PRECISE', 'ERFC.PRECISE']) {
    const result = (args: string) => resultOfFormula(name + '(' + args + ')')
    for (const args of ['', '1,2,3', '"bad"']) expect(result(args)).toBe('#VALUE!')
    expect(result('NA()')).toBe('#N/A')
    expect(result('TRUE')).toBe(result('1'))
    expect(result('FALSE')).toBe(result('0'))
    expect(result('A1')).toBe(result('0'))
    expect(result('"2"')).toBe(result('2'))
    if (name !== 'ERF') expect(result('1,2')).toBe('#VALUE!')
  }
  expect(resultOfFormula('ERF(1,1/0)')).toBe('#DIV/0!')
  expect(resultOfFormula('ERF(1,"bad")')).toBe('#VALUE!')
})

it('N12 updates error function arrays and complements on a range edit [cap:FN-ERF] [cap:FN-ERFC] [cap:FN-ERF_PRECISE] [cap:FN-ERFC_PRECISE]', () => {
  const cells = worked({ A1: 0, A2: 1, B1: '=ERF(A1:A2)', C1: '=ERFC(A1:A2)', D1: '=ERF.PRECISE(A1:A2)', E1: '=ERFC.PRECISE(A1:A2)', F1: '=B1#+E1#' })
  expect(cells.values('B1', 'C1', 'D1', 'E1', 'F1')).toEqual([0, 1, 0, 1, 1])
  cells.type({ A1: 1 })
  expect(cells.values('B1', 'C1', 'D1', 'E1')).toEqual(cells.values('B2', 'C2', 'D2', 'E2'))
  expect(cells.value('F1')).toBe(1)
})
