import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { orNumberError } from '../../values/annuity.ts'
import { investmentTerm } from '../../values/investment-term.ts'

export const accrintm = defineFunction({
  name: 'ACCRINTM', takes: ['strict', 'strict', 'strict', 'strict?', 'strict?'], errors: 'passed',
  calculate: (desk, issue, settlement, rate, par, basis) => {
    const years = investmentTerm(desk, issue, settlement, basis)
    if (typeof years !== 'number') return years
    return rate <= 0 || (par ?? 1000) <= 0 ? failures.number : orNumberError((par ?? 1000) * rate * years)
  },
})
