import { compensatedSum } from '../../values/compensated-sum.ts'
import { defineFunction } from '../../values/define-function.ts'
import { eachPair } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const prob = defineFunction({
  name: 'PROB', takes: ['array', 'array', 'number??', 'number??'], errors: 'passed',
  calculate: (desk, outcomes, probabilities, lower = 0, upper = lower) => {
    const all: number[] = [], included: number[] = []
    const problem = eachPair(desk, outcomes, probabilities, (x, weight) => {
      all.push(weight)
      if (lower <= x && x <= upper) included.push(weight)
    })
    if (problem !== undefined) return problem
    if (all.some((weight) => weight <= 0 || weight > 1) || compensatedSum(all) !== 1) return failures.number
    return compensatedSum(included)
  },
})
