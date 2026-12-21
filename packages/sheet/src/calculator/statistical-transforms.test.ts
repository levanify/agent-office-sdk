import { expect, it } from 'vitest'
import { transformsExamples } from './transforms-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares FISHER with independent statistical values [cap:FN-FISHER]', () => {
  for (const [formula, reference] of transformsExamples['FISHER']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares FISHERINV with independent statistical values [cap:FN-FISHERINV]', () => {
  for (const [formula, reference] of transformsExamples['FISHERINV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares LOGNORM.DIST with independent statistical values [cap:FN-LOGNORM_DIST]', () => {
  for (const [formula, reference] of transformsExamples['LOGNORM.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares LOGNORMDIST with independent statistical values [cap:FN-LOGNORMDIST]', () => {
  for (const [formula, reference] of transformsExamples['LOGNORMDIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares LOGNORM.INV with independent statistical values [cap:FN-LOGNORM_INV]', () => {
  for (const [formula, reference] of transformsExamples['LOGNORM.INV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares LOGINV with independent statistical values [cap:FN-LOGINV]', () => {
  for (const [formula, reference] of transformsExamples['LOGINV']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares CONFIDENCE.NORM with independent statistical values [cap:FN-CONFIDENCE_NORM]', () => {
  for (const [formula, reference] of transformsExamples['CONFIDENCE.NORM']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares CONFIDENCE with independent statistical values [cap:FN-CONFIDENCE]', () => {
  for (const [formula, reference] of transformsExamples['CONFIDENCE']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 distinguishes invalid domains from coercion at statistical boundaries [cap:FN-FISHER] [cap:FN-FISHERINV] [cap:FN-LOGNORM_DIST] [cap:FN-LOGNORMDIST] [cap:FN-LOGNORM_INV] [cap:FN-LOGINV] [cap:FN-CONFIDENCE_NORM] [cap:FN-CONFIDENCE]', () => {
  for (const formula of ['FISHER()', 'FISHERINV(1,2)', 'LOGNORM.DIST(1,2,3)', 'LOGNORMDIST(1,0,1,TRUE)', 'LOGNORM.INV("x",0,1)', 'LOGINV(0.5,0)', 'CONFIDENCE.NORM(0.1,2)', 'CONFIDENCE(0.1,2,"x")']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['FISHER(1)', 'FISHER(-1)', 'FISHER(1.1)', 'LOGNORM.DIST(0,0,1,TRUE)', 'LOGNORM.DIST(-1,0,1,FALSE)', 'LOGNORMDIST(2,0,0)', 'LOGNORM.INV(1,0,1)', 'LOGINV(0,0,1)', 'LOGINV(0.5,0,-2)', 'LOGNORM.INV(0.5,800,1)', 'CONFIDENCE(1,2,4)', 'CONFIDENCE.NORM(0,2,4)', 'CONFIDENCE(0.5,-1,4)', 'CONFIDENCE.NORM(0.5,1,0.9)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('FISHER(A1)')).toBe(0)
  expect(resultOfFormula('FISHERINV(TRUE)')).toBe(resultOfFormula('FISHERINV(1)'))
  expect(resultOfFormula('CONFIDENCE("0.05",2,4.9)')).toBeCloseTo(1.959963984540054, 13)
  expect(resultOfFormula('LOGNORM.DIST(1,0,1,NA())')).toBe('#N/A')
  expect(resultOfFormula('LOGNORM.DIST(1,0,1,FALSE)')).toBeCloseTo(0.3989422804014327, 14)
})

it('N12 recalculates transformed arrays when one input becomes invalid [cap:FN-FISHER] [cap:FN-FISHERINV] [cap:FN-LOGNORM_DIST] [cap:FN-LOGNORMDIST] [cap:FN-LOGNORM_INV] [cap:FN-LOGINV] [cap:FN-CONFIDENCE_NORM] [cap:FN-CONFIDENCE]', () => {
  const cells = worked({
    A1: 0.5, A2: 0.25, B1: '=FISHER(A1:A2)', C1: '=FISHERINV(A1:A2)',
    D1: '=LOGNORM.DIST(A1:A2,0,1,TRUE)', E1: '=LOGNORMDIST(A1:A2,0,1)',
    F1: '=LOGNORM.INV(A1:A2,0,1)', G1: '=LOGINV(A1:A2,0,1)',
    H1: '=CONFIDENCE.NORM(A1:A2,2,4)', I1: '=CONFIDENCE(A1:A2,2,4)',
  })
  expect(cells.values('F1', 'G1')).toEqual([1, 1])
  const other = cells.values('B2', 'C2', 'D2', 'E2', 'F2', 'G2', 'H2', 'I2')
  expect(other.every((value) => typeof value === 'number')).toBe(true)
  cells.type({ A1: 0.25 })
  expect(cells.values('B1', 'C1', 'D1', 'E1', 'F1', 'G1', 'H1', 'I1')).toEqual(other)
  cells.type({ A1: '=NA()' })
  expect(cells.values('B1', 'C1', 'D1', 'E1', 'F1', 'G1', 'H1', 'I1')).toEqual(Array(8).fill('#N/A'))
  expect(cells.values('B2', 'C2', 'D2', 'E2', 'F2', 'G2', 'H2', 'I2')).toEqual(other)
})
