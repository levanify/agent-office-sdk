import { defineFunction } from '../../values/define-function.ts'
import { numbersIn } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const mode = defineFunction({
  name: 'MODE', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => {
    const found = numbersIn(desk, inputs), counts = new Map<number, number>()
    if ('error' in found) return found
    for (const n of found) counts.set(n, (counts.get(n) ?? 0) + 1)
    const [first] = [...counts].sort(([, a], [, b]) => b - a)
    return first === undefined || first[1] < 2 ? failures.missing : first[0]
  },
})
