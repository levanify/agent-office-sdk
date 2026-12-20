import { defineFunction } from '../../values/define-function.ts'
import { numbersIn } from '../../values/samples.ts'
import { eachNumber } from '../../values/totals.ts'
import { Block } from '../../values/value.ts'

export const frequency = defineFunction({
  name: 'FREQUENCY', takes: ['values', 'values'], gives: 'block', errors: 'passed',
  calculate: (desk, data, bins) => {
    const bounds = numbersIn(desk, [bins])
    if ('error' in bounds) return bounds
    const ordered = bounds.map((limit, index) => ({ limit, index })).sort((a, b) => a.limit - b.limit)
    const counts = Array.from({ length: bounds.length + 1 }, () => 0)
    const problem = eachNumber(desk, [data], (number) => {
      let low = 0, high = ordered.length
      while (low < high) {
        const middle = Math.floor((low + high) / 2)
        if ((ordered[middle]?.limit ?? 0) < number) low = middle + 1
        else high = middle
      }
      const bin = ordered[low]?.index ?? bounds.length
      counts[bin] = (counts[bin] ?? 0) + 1
    })
    return problem ?? new Block(counts.length, 1, counts)
  },
})
