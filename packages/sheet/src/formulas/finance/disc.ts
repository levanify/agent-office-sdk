import { defineFunction } from '../../values/define-function.ts'
import { dayGiven } from '../../values/calendar.ts'
import { basisFrom, yearFraction } from '../../values/day-count.ts'
import { failures } from '../../values/value.ts'

export const disc = defineFunction({
  name: 'DISC', takes: ['strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settled, matures, price, redemption, how) => {
    const settlement = dayGiven(desk, settled), maturity = dayGiven(desk, matures), basis = basisFrom(how)
    if ('error' in settlement) return settlement
    if ('error' in maturity) return maturity
    if (basis === undefined || settlement.serial >= maturity.serial || price <= 0 || redemption <= 0) return failures.number
    const years = yearFraction(settlement, maturity, basis)
    return years === 0 ? failures.number : (1 - price / redemption) / years
  },
})
