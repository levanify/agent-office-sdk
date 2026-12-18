import { futureOf } from '../../values/annuity.ts'
import { defineFunction } from '../../values/define-function.ts'
import { closeEnough, rootNear } from '../../values/root-search.ts'
import { failures } from '../../values/value.ts'

export const rate = defineFunction({
  name: 'RATE', takes: ['number', 'number', 'number', 'number?', 'number?', 'number?'], errors: 'passed',
  calculate: (_, periods, payment, present, future = 0, atStart = 0, guess = 0.1) => {
    const owed = (r: number): number => future - futureOf(r, periods, payment, present, atStart)
    if (guess <= -1) return failures.value
    const found = rootNear(guess, owed(guess) > 0 ? 'down' : 'up', owed, Math.abs(present) + Math.abs(payment * periods) + Math.abs(future))
    return found !== undefined && found > closeEnough - 1 ? found : failures.number
  },
})
