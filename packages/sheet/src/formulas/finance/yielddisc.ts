import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { orNumberError } from '../../values/annuity.ts'
import { investmentTerm } from '../../values/investment-term.ts'

export const yielddisc = defineFunction({
  name: 'YIELDDISC', takes: ['strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, price, redemption, basis) => {
    const years = investmentTerm(desk, settlement, maturity, basis)
    if (typeof years !== 'number') return years
    return price <= 0 || redemption <= 0 || years === 0 ? failures.number : orNumberError((redemption - price) / price / years)
  },
})
