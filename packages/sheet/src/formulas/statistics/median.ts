import { defineFunction } from '../../values/define-function.ts'
import { ascending, numbersIn } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const median = defineFunction({
  name: 'MEDIAN', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => {
    const found = numbersIn(desk, inputs)
    if ('error' in found) return found
    const sorted = ascending(found), half = sorted.length >> 1, upper = sorted[half], lower = sorted[half - 1]
    if (upper === undefined) return failures.number
    if (sorted.length % 2 === 1 || lower === undefined) return upper
    const sum = lower + upper
    return Number.isFinite(sum) ? sum / 2 : lower / 2 + upper / 2
  },
})
