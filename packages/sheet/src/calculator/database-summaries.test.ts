import { expect, it } from 'vitest'
import { summariesExamples } from './summaries-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares DAVERAGE with independently selected records [cap:FN-DAVERAGE]', () => {
  for (const [formula, reference] of summariesExamples.DAVERAGE) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares DMAX with independently selected records [cap:FN-DMAX]', () => {
  for (const [formula, reference] of summariesExamples.DMAX) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares DMIN with independently selected records [cap:FN-DMIN]', () => {
  for (const [formula, reference] of summariesExamples.DMIN) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares DPRODUCT with independently selected records [cap:FN-DPRODUCT]', () => {
  for (const [formula, reference] of summariesExamples.DPRODUCT) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares DSTDEV with independently selected records [cap:FN-DSTDEV]', () => {
  for (const [formula, reference] of summariesExamples.DSTDEV) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares DSTDEVP with independently selected records [cap:FN-DSTDEVP]', () => {
  for (const [formula, reference] of summariesExamples.DSTDEVP) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares DVAR with independently selected records [cap:FN-DVAR]', () => {
  for (const [formula, reference] of summariesExamples.DVAR) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares DVARP with independently selected records [cap:FN-DVARP]', () => {
  for (const [formula, reference] of summariesExamples.DVARP) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks database summaries boundaries for invalid fields, incomplete criteria and arity [cap:FN-DAVERAGE] [cap:FN-DMAX] [cap:FN-DMIN] [cap:FN-DPRODUCT] [cap:FN-DSTDEV] [cap:FN-DSTDEVP] [cap:FN-DVAR] [cap:FN-DVARP]', () => {
  for (const name of ['DAVERAGE', 'DMAX', 'DMIN', 'DPRODUCT', 'DSTDEV', 'DSTDEVP', 'DVAR', 'DVARP']) {
    for (const args of ['(1,2)', '(1,2,3,4)', '({"N";1},0,{"N";1})', '({"N";1},2,{"N";1})', '({"N";1},"x",{"N";1})', '({"N";1},1,{"x";1})', '({"N";1},1,"N")']) {
      expect(resultOfFormula(name + args), name + args).toBe('#VALUE!')
    }
    expect(resultOfFormula(name + '({"N";1},NA(),{"N";1})')).toBe('#N/A')
  }
})

it('N02 recalculates all database statistics through blanks, a single match and errors [cap:FN-DAVERAGE] [cap:FN-DMAX] [cap:FN-DMIN] [cap:FN-DPRODUCT] [cap:FN-DSTDEV] [cap:FN-DSTDEVP] [cap:FN-DVAR] [cap:FN-DVARP]', () => {
  const book = worked({
    A1: 'K', B1: 'V', A2: 1, B2: 2, A3: 1, B3: 6, A4: 1, B4: 10, A5: 2, B5: 'text', A6: 1,
    C1: 'K', C2: 1, D1: '=DAVERAGE(A1:B6,2,C1:C2)', D2: '=DMAX(A1:B6,2,C1:C2)', D3: '=DMIN(A1:B6,2,C1:C2)', D4: '=DPRODUCT(A1:B6,2,C1:C2)',
    D5: '=DSTDEV(A1:B6,2,C1:C2)', D6: '=DSTDEVP(A1:B6,2,C1:C2)', D7: '=DVAR(A1:B6,2,C1:C2)', D8: '=DVARP(A1:B6,2,C1:C2)',
  })
  const read = () => book.values('D1', 'D2', 'D3', 'D4', 'D5', 'D6', 'D7', 'D8')
  expect(read()).toEqual([6, 10, 2, 120, 4, expect.closeTo(3.265986323710904, 12), 16, expect.closeTo(32 / 3, 12)])
  book.type({ C2: 2 })
  expect(read()).toEqual(['#DIV/0!', 0, 0, 0, '#DIV/0!', '#DIV/0!', '#DIV/0!', '#DIV/0!'])
  book.type({ B5: -8 })
  expect(read()).toEqual([-8, -8, -8, -8, '#DIV/0!', 0, '#DIV/0!', 0])
  book.type({ B5: '=NA()' })
  expect(read()).toEqual(Array(8).fill('#N/A'))
  book.type({ C2: 3 })
  expect(read()).toEqual(['#DIV/0!', 0, 0, 0, '#DIV/0!', '#DIV/0!', '#DIV/0!', '#DIV/0!'])
})

it('N05 retains finite database results after extreme intermediate products and sums [cap:FN-DAVERAGE] [cap:FN-DPRODUCT] [cap:FN-DSTDEV] [cap:FN-DSTDEVP]', () => {
  expect(resultOfFormula('DAVERAGE({"V";1E308;1E308},1,{"V";">0"})')).toBe(1e308)
  expect(resultOfFormula('DAVERAGE({"V";1E30;3;-1E30},1,{"V";"<>0"})')).toBe(1)
  for (const [values, expected] of [['1E308;1E308;1E-308', 1e308], ['1E-290;1E-290;1E290', 1e-290]] as const) {
    const value = resultOfFormula('DPRODUCT({"V";' + values + '},1,{"V";">0"})')
    expect(Number(value) / expected).toBeCloseTo(1, 12)
  }
  expect(resultOfFormula('DPRODUCT({"V";1E308;1E308;0},1,{"V";">=0"})')).toBe(0)
  expect(Number(resultOfFormula('DSTDEV({"V";-1E200;1E200},1,{"V";"<>0"})')) / 1e200).toBeCloseTo(Math.SQRT2, 13)
  expect(resultOfFormula('DSTDEVP({"V";-1E200;1E200},1,{"V";"<>0"})')).toBe(1e200)
})
