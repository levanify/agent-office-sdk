import { defineFunction } from '../../values/define-function.ts'
import { finitePopulation } from '../../values/finite-population.ts'

export const hypgeomDist = defineFunction({
  name: 'HYPGEOM.DIST', takes: ['number', 'number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: finitePopulation,
})
