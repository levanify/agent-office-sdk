import { defineFunction } from '../../values/define-function.ts'
import { ascending, mean, numbersIn, sampleCenter } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const trimmean = defineFunction({
  name: 'TRIMMEAN', takes: ['values', 'number'], errors: 'passed',
  calculate: (desk, values, fraction) => {
    if (fraction < 0 || fraction > 1) return failures.number
    const found = numbersIn(desk, [values])
    if ('error' in found) return found
    const exclude = Math.floor(found.length * fraction / 2)
    if (2 * exclude === found.length) return failures.zero
    const kept = exclude === 0 ? found : ascending(found).slice(exclude, found.length - exclude)
    const average = mean(kept)
    if (Number.isFinite(average)) return average
    const { origin, scale, middle } = sampleCenter(kept)
    return origin + scale * middle
  },
})
