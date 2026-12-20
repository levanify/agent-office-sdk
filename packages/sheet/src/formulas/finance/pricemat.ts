import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { orNumberError } from '../../values/annuity.ts'
import { maturityAmounts } from '../../values/investment-term.ts'

export const pricemat = defineFunction({
  name: 'PRICEMAT', takes: ['strict', 'strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, issue, rate, yieldRate, basis) => {
    const amounts = maturityAmounts(desk, settlement, maturity, issue, rate, basis)
    if ('error' in amounts) return amounts
    return yieldRate < 0 ? failures.number : orNumberError(amounts.redemption / (1 + yieldRate * amounts.term) - amounts.accrued)
  },
})
