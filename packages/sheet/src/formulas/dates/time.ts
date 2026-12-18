import { secondsInDay } from '../../values/clock.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

const farthest = 32_767
export const time = defineFunction({
  name: 'TIME', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (_, hour, minute, second) => {
    const parts = [hour, minute, second].map(Math.trunc), [h = 0, m = 0, s = 0] = parts, total = h * 3600 + m * 60 + s
    return total < 0 || parts.some((x) => Math.abs(x) > farthest) ? failures.number : total % secondsInDay / secondsInDay
  },
})
