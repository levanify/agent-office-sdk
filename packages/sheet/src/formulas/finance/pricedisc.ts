import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { orNumberError } from '../../values/annuity.ts'
import { investmentTerm } from '../../values/investment-term.ts'

export const pricedisc = defineFunction({
  name: 'PRICEDISC', takes: ['strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, discount, redemption, basis) => {
    const years = investmentTerm(desk, settlement, maturity, basis)
    if (typeof years !== 'number') return years
    return discount <= 0 || redemption <= 0 ? failures.number : orNumberError(redemption * (1 - discount * years))
  },
})
