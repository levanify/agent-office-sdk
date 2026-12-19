import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const formulatext = defineFunction({
  name: 'FORMULATEXT', takes: ['range'], errors: 'swallowed', asks: ['places', 'names', 'looks'],
  calculate: (desk, of) => desk.about(of, 0, 0).formulaText ?? failures.missing,
})
