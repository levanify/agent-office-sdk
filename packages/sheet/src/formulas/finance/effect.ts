import { defineFunction } from '../../values/define-function.ts'
import { orNumberError } from '../../values/annuity.ts'
import { failures } from '../../values/value.ts'
import { power } from '@office/core'

export const effect = defineFunction({
  name: 'EFFECT', takes: ['strict', 'strict'], errors: 'passed',
  calculate: (_, nominal, often) => { const times = Math.trunc(often); return nominal <= 0 || times < 1 ? failures.number : orNumberError(power(1 + nominal / times, times) - 1) },
})
