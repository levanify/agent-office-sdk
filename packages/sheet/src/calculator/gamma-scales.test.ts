import { expect, it } from 'vitest'
import { resultOfFormula } from './worked-workbook.ts'

it('N05 retains a small gamma probability when observation over scale is subnormal [cap:FN-GAMMA_DIST]', () => {
  expect(resultOfFormula('GAMMA.DIST(3E-200,0.5,1E124,TRUE)*1E162'), 'GAMMA.DIST').toBeCloseTo(2 * Math.sqrt(3 / Math.PI), 11)
})

it('N05 retains a finite gamma density when observation over scale is subnormal [cap:FN-GAMMADIST]', () => {
  expect(resultOfFormula('GAMMADIST(3E-200,0.5,1E124,FALSE)/1E38'), 'GAMMADIST').toBeCloseTo(1 / Math.sqrt(3 * Math.PI), 11)
})

it('N05 compares both tails at a hundred million events with normalized mass sums [cap:FN-GAMMA_DIST] [cap:FN-GAMMADIST] [cap:FN-POISSON_DIST] [cap:FN-POISSON]', () => {
  const examples = [
    [100000000, 0.49998670192398587, 0.5000132980760141],
    [100010000, 0.841332647733951, 0.15866735226604903],
    [100030000, 0.9986492893409539, 0.001350710659046165],
  ] as const
  for (const [shape, lower, upper] of examples) {
    for (const name of ['POISSON', 'POISSON.DIST']) expect(resultOfFormula(name + '(' + (shape - 1) + ',1E8,TRUE)'), name).toBeCloseTo(lower, 13)
    for (const name of ['GAMMADIST', 'GAMMA.DIST']) expect(resultOfFormula(name + '(1E8,' + shape + ',1,TRUE)'), name).toBeCloseTo(upper, 13)
  }
})
