import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { orNumberError } from '../../values/annuity.ts'
import { maturityAmounts } from '../../values/investment-term.ts'

export const yieldmat = defineFunction({
  name: 'YIELDMAT', takes: ['strict', 'strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, issue, rate, price, basis) => {
    const amounts = maturityAmounts(desk, settlement, maturity, issue, rate, basis)
    if ('error' in amounts) return amounts
    return price <= 0 ? failures.number : orNumberError((amounts.redemption / (price + amounts.accrued) - 1) / amounts.term)
  },
})
