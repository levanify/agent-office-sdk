import { defineFunction } from '../../values/define-function.ts'
import { eachValue } from '../../values/totals.ts'
import { Range, failures, isFailure } from '../../values/value.ts'

export const mode = defineFunction({
  name: 'MODE', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => {
    const counts = new Map<number, number>()
    for (const input of inputs) {
      const single = input instanceof Range && input.single
      const problem = eachValue(desk, input, (value, inside) => {
        if (!inside && typeof value === 'string' && desk.legacyTextArguments) return failures.value
        if (typeof value === 'number') counts.set(value, (counts.get(value) ?? 0) + 1)
        return isFailure(value) ? value : single && value === null ? failures.value : undefined
      })
      if (problem !== undefined) return problem
    }
    const [first] = [...counts].sort(([, a], [, b]) => b - a)
    return first === undefined || first[1] < 2 ? failures.missing : first[0]
  },
})
