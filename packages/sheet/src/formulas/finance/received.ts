import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { orNumberError } from '../../values/annuity.ts'
import { investmentTerm } from '../../values/investment-term.ts'

export const received = defineFunction({
  name: 'RECEIVED', takes: ['strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, investment, discount, basis) => {
    const years = investmentTerm(desk, settlement, maturity, basis)
    if (typeof years !== 'number') return years
    return investment <= 0 || discount <= 0 || discount * years >= 1 ? failures.number : orNumberError(investment / (1 - discount * years))
  },
})
