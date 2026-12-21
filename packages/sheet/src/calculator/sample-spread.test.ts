import { expect, it } from 'vitest'
import { spreadExamples } from './spread-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares AVEDEV with exact rational samples [cap:FN-AVEDEV]', () => {
  for (const [formula, reference] of spreadExamples.AVEDEV) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares DEVSQ with exact rational samples [cap:FN-DEVSQ]', () => {
  for (const [formula, reference] of spreadExamples.DEVSQ) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares VARA with exact rational samples [cap:FN-VARA]', () => {
  for (const [formula, reference] of spreadExamples.VARA) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares VARPA with exact rational samples [cap:FN-VARPA]', () => {
  for (const [formula, reference] of spreadExamples.VARPA) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares STDEVA with exact rational samples [cap:FN-STDEVA]', () => {
  for (const [formula, reference] of spreadExamples.STDEVA) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares STDEVPA with exact rational samples [cap:FN-STDEVPA]', () => {
  for (const [formula, reference] of spreadExamples.STDEVPA) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 keeps STDEV translation invariant for large observations [cap:FN-STDEV]', () => {
  expect(resultOfFormula('STDEV(1E14,1E14+1,1E14+3)'), 'STDEV').toBeCloseTo(Math.sqrt(7 / 3), 12)
  expect(resultOfFormula('STDEV(1E308,1E308)')).toBe(0)
})

it('N05 keeps STDEVP translation invariant for large observations [cap:FN-STDEVP]', () => {
  expect(resultOfFormula('STDEVP(1E14,1E14+1,1E14+3)'), 'STDEVP').toBeCloseTo(Math.sqrt(14 / 9), 12)
  expect(resultOfFormula('STDEVP(1E308,1E308)')).toBe(0)
})

it('N05 keeps STDEV.S translation invariant for large observations [cap:FN-STDEV_S]', () => {
  expect(resultOfFormula('STDEV.S(1E14,1E14+1,1E14+3)'), 'STDEV.S').toBeCloseTo(Math.sqrt(7 / 3), 12)
  expect(resultOfFormula('STDEV.S(1E308,1E308)')).toBe(0)
})

it('N05 keeps STDEV.P translation invariant for large observations [cap:FN-STDEV_P]', () => {
  expect(resultOfFormula('STDEV.P(1E14,1E14+1,1E14+3)'), 'STDEV.P').toBeCloseTo(Math.sqrt(14 / 9), 12)
  expect(resultOfFormula('STDEV.P(1E308,1E308)')).toBe(0)
})

it('N05 keeps VAR translation invariant for large observations [cap:FN-VAR]', () => {
  expect(resultOfFormula('VAR(1E14,1E14+1,1E14+3)'), 'VAR').toBeCloseTo(7 / 3, 12)
  expect(resultOfFormula('VAR(1E308,1E308)')).toBe(0)
})

it('N05 keeps VARP translation invariant for large observations [cap:FN-VARP]', () => {
  expect(resultOfFormula('VARP(1E14,1E14+1,1E14+3)'), 'VARP').toBeCloseTo(14 / 9, 12)
  expect(resultOfFormula('VARP(1E308,1E308)')).toBe(0)
})

it('N05 keeps VAR.S translation invariant for large observations [cap:FN-VAR_S]', () => {
  expect(resultOfFormula('VAR.S(1E14,1E14+1,1E14+3)'), 'VAR.S').toBeCloseTo(7 / 3, 12)
  expect(resultOfFormula('VAR.S(1E308,1E308)')).toBe(0)
})

it('N05 keeps VAR.P translation invariant for large observations [cap:FN-VAR_P]', () => {
  expect(resultOfFormula('VAR.P(1E14,1E14+1,1E14+3)'), 'VAR.P').toBeCloseTo(14 / 9, 12)
  expect(resultOfFormula('VAR.P(1E308,1E308)')).toBe(0)
})

it('N05 checks mixed sample boundaries [cap:FN-AVEDEV] [cap:FN-DEVSQ] [cap:FN-VARA] [cap:FN-VARPA] [cap:FN-STDEVA] [cap:FN-STDEVPA]', () => {
  for (const name of ['AVEDEV', 'DEVSQ', 'VARA', 'VARPA', 'STDEVA', 'STDEVPA']) {
    const result = (args: string) => resultOfFormula(name + '(' + args + ')')
    expect(result('')).toBe('#VALUE!')
    expect(result('A1:A3')).toBe('#DIV/0!')
    expect(result('"bad",1')).toBe('#VALUE!')
    expect(result('1,NA()')).toBe('#N/A')
    expect(result('TRUE,"3",FALSE')).toBe(result('1,3,0'))
    expect(result('3')).toBe(name === 'VARA' || name === 'STDEVA' ? '#DIV/0!' : 0)
  }
  expect(resultOfFormula('STDEVPA(-1E200,1E200)')).toBe(1E200)
  expect(resultOfFormula('STDEVA(-1E-200,1E-200)/1E-200')).toBeCloseTo(Math.sqrt(2), 12)
  expect(resultOfFormula('VARPA(1E200,-1E200)')).toBe('#NUM!')
  expect(resultOfFormula('AVEDEV(1E308,-1E308)')).toBe(1E308)
})

it('N05 observes text, logical and blank cells in deviation ranges [cap:FN-AVEDEV] [cap:FN-DEVSQ] [cap:FN-VARA] [cap:FN-VARPA] [cap:FN-STDEVA] [cap:FN-STDEVPA]', () => {
  const cells = worked({
    A1: 0, A2: 2, A3: 'word', A4: true, B1: '=AVEDEV(A1:A5)', B2: '=DEVSQ(A1:A5)',
    B3: '=VARA(A1:A5)', B4: '=VARPA(A1:A5)', B5: '=STDEVA(A1:A5)', B6: '=STDEVPA(A1:A5)',
  })
  const read = () => cells.values('B1', 'B2', 'B3', 'B4', 'B5', 'B6')
  expect(read()).toEqual([1, 2, expect.closeTo(11 / 12, 12), 11 / 16, expect.closeTo(Math.sqrt(11 / 12), 12), expect.closeTo(Math.sqrt(11 / 16), 12)])
  cells.type({ A3: 4 })
  expect(read()).toEqual([expect.closeTo(4 / 3, 12), 8, expect.closeTo(35 / 12, 12), 35 / 16, expect.closeTo(Math.sqrt(35 / 12), 12), expect.closeTo(Math.sqrt(35 / 16), 12)])
  cells.type({ A5: '=NA()' })
  expect(read()).toEqual(Array(6).fill('#N/A'))
})
