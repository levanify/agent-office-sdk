import { defineFunction } from '../../values/define-function.ts'
import { sumOfInstalments } from '../../values/annuity.ts'

export const cumipmt = defineFunction({
  name: 'CUMIPMT', takes: ['strict', 'strict', 'strict', 'strict', 'strict', 'strict'], errors: 'passed',
  calculate: (_, rate, periods, present, from, to, atStart) => sumOfInstalments({ rate, periods, present, from, to, atStart }, 'interest'),
})
