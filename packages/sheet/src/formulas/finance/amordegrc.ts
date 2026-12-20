import { defineFunction } from '../../values/define-function.ts'
import { firstDepreciation } from '../../values/first-depreciation.ts'
import { failures } from '../../values/value.ts'

export const amordegrc = defineFunction({
  name: 'AMORDEGRC', takes: ['strict', 'strict', 'strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, cost, purchased, first, salvage, period, rate, basis) => {
    const opening = firstDepreciation(desk, cost, purchased, first, salvage, period, rate, basis)
    if ('error' in opening) return opening
    const life = 1 / rate
    if (life < 3 || (life > 4 && life < 5)) return failures.number
    if (opening.index > Math.ceil(life)) return 0
    const annual = rate * (life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5)
    const initial = Math.round(cost * annual * opening.years)
    if (opening.index === 0) return initial
    desk.spend(opening.index)
    let balance = cost - initial
    for (let i = 1; i <= opening.index; i++) {
      const amount = Math.round(balance * annual)
      if (amount === 0 || balance <= salvage) return 0
      if (balance - amount < salvage) return opening.index === i ? Math.round(balance / 2) : 0
      if (i === opening.index) return amount
      balance -= amount
    }
    return 0
  },
})
