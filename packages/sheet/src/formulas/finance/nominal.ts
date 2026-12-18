import { defineFunction } from '../../values/define-function.ts'
import { orNumberError } from '../../values/annuity.ts'
import { failures } from '../../values/value.ts'
import { power } from '@office/core'

export const nominal = defineFunction({
  name: 'NOMINAL', takes: ['strict', 'strict'], errors: 'passed',
  calculate: (_, effective, often) => { const times = Math.trunc(often); return effective <= 0 || times < 1 ? failures.number : orNumberError((power(1 + effective, 1 / times) - 1) * times) },
})
