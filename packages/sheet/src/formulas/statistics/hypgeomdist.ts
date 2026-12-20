import { defineFunction } from '../../values/define-function.ts'
import { finitePopulation } from '../../values/finite-population.ts'

export const hypgeomdist = defineFunction({
  name: 'HYPGEOMDIST', takes: ['number', 'number', 'number', 'number'], errors: 'passed',
  calculate: finitePopulation,
})
