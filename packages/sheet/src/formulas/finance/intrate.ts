import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { orNumberError } from '../../values/annuity.ts'
import { investmentTerm } from '../../values/investment-term.ts'

export const intrate = defineFunction({
  name: 'INTRATE', takes: ['strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, investment, redemption, basis) => {
    const years = investmentTerm(desk, settlement, maturity, basis)
    if (typeof years !== 'number') return years
    return investment <= 0 || redemption <= 0 || years === 0 ? failures.number : orNumberError((redemption - investment) / investment / years)
  },
})
