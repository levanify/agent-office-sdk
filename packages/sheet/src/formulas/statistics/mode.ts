import { defineFunction } from '../../values/define-function.ts'
import { eachValue } from '../../values/totals.ts'
import { Block, Range, Several, failures, isFailure } from '../../values/value.ts'

export const mode = defineFunction({
  name: 'MODE', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => {
    const counts = new Map<number, number>()
    for (const input of inputs) {
      const list = input instanceof Range ? !input.single : input instanceof Block || input instanceof Several
      const problem = eachValue(desk, input, (value) => {
        if (typeof value === 'number') counts.set(value, (counts.get(value) ?? 0) + 1)
        return isFailure(value) ? value : typeof value === 'number' || list ? undefined : failures.value
      })
      if (problem !== undefined) return problem
    }
    const [first] = [...counts].sort(([, a], [, b]) => b - a)
    return first === undefined || first[1] < 2 ? failures.missing : first[0]
  },
})
