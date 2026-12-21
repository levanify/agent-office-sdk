import { defineFunction } from '../../values/define-function.ts'
import { fQuantile } from '../../values/variance-ratio.ts'

export const fInvRt = defineFunction({
  name: 'F.INV.RT', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: fQuantile,
})
