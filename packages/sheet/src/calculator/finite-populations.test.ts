import { expect, it } from 'vitest'
import { hypergeoExamples } from './hypergeo-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares HYPGEOM.DIST with exact samples without replacement [cap:FN-HYPGEOM_DIST]', () => {
  for (const [formula, reference] of hypergeoExamples['HYPGEOM.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares HYPGEOMDIST with exact samples without replacement [cap:FN-HYPGEOMDIST]', () => {
  for (const [formula, reference] of hypergeoExamples['HYPGEOMDIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 checks finite population boundaries and forced outcomes [cap:FN-HYPGEOM_DIST] [cap:FN-HYPGEOMDIST]', () => {
  for (const formula of ['HYPGEOM.DIST(1,2,3,4)', 'HYPGEOMDIST(1,2,3,4,TRUE)', 'HYPGEOMDIST(1,"x",2,4)']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['HYPGEOM.DIST(-1,2,2,4,TRUE)', 'HYPGEOMDIST(1,0,2,4)', 'HYPGEOMDIST(0,2,0,4)', 'HYPGEOMDIST(1,2,3,0)', 'HYPGEOMDIST(3,2,3,4)', 'HYPGEOMDIST(2,2,1,4)', 'HYPGEOMDIST(1,3,3,4)', 'HYPGEOM.DIST(1,2,5,4,TRUE)', 'HYPGEOMDIST(1,5,2,4)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  for (const formula of ['HYPGEOM.DIST(2,2,4,4,FALSE)', 'HYPGEOMDIST(2,4,2,4)', 'HYPGEOM.DIST(2,2,2,4,TRUE)']) expect(resultOfFormula(formula), formula).toBe(1)
  expect(resultOfFormula('HYPGEOM.DIST(NA(),2,2,4,TRUE)')).toBe('#N/A')
  expect(resultOfFormula('HYPGEOMDIST(1.8,2.4,"2",4.9)')).toBeCloseTo(2 / 3, 13)
  expect(resultOfFormula('HYPGEOM.DIST(1,2,2,4,TRUE)')).toBeCloseTo(5 / 6, 13)
  expect(resultOfFormula('HYPGEOM.DIST(4999,9999,500000,1000000,TRUE)')).toBeCloseTo(0.5, 12)
})

it('N12 updates probability arrays when a success becomes unavoidable [cap:FN-HYPGEOM_DIST] [cap:FN-HYPGEOMDIST]', () => {
  const book = worked({ A1: 0, A2: 1, B1: 2, C1: '=HYPGEOM.DIST(A1:A2,2,B1,4,TRUE)', D1: '=HYPGEOMDIST(A1:A2,2,B1,4)' })
  expect(book.values('C1', 'D1', 'C2', 'D2')).toEqual([expect.closeTo(1 / 6, 13), expect.closeTo(1 / 6, 13), expect.closeTo(5 / 6, 13), expect.closeTo(2 / 3, 13)])
  book.type({ B1: 3 })
  expect(book.values('C1', 'D1', 'C2', 'D2')).toEqual(['#NUM!', '#NUM!', expect.closeTo(0.5, 13), expect.closeTo(0.5, 13)])
  book.type({ A1: 2 })
  expect(book.values('C1', 'D1')).toEqual([1, expect.closeTo(0.5, 13)])
})
