import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { power } from '@office/core'

const tries = 100, firstStep = 1.01, closeEnough = 1e-7
export const rate = defineFunction({
  name: 'RATE', takes: ['number', 'number', 'number', 'number?', 'number?', 'number?'], errors: 'passed',
  calculate: (_, periods, payment, present, future = 0, atStart = 0, guess = 0.1) => {
    const balance = (r: number): number => {
      if (Math.abs(r) < 1e-12) return present + payment * periods + future
      const growth = power(1 + r, periods)
      return present * growth + payment * (1 + r * (atStart === 0 ? 0 : 1)) * (growth - 1) / r + future
    }
    let before = guess, beforeGap = balance(before), now = guess === 0 ? firstStep - 1 : guess * firstStep, gap = balance(now)
    for (let i = 0; i < tries && gap !== beforeGap; i++) {
      const next = now - gap * (now - before) / (gap - beforeGap), step = Math.abs(next - now)
      before = now
      beforeGap = gap
      now = next
      gap = balance(now)
      if (step < closeEnough) break
    }
    return Number.isFinite(now) && Math.abs(gap) < 1e-6 * Math.max(1, Math.abs(present), Math.abs(future)) ? now : failures.number
  },
})
