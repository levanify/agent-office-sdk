import { defineFunction } from '../../values/define-function.ts'
import { errorBeyond } from '../../values/normal.ts'

export const erfcPrecise = defineFunction({
  name: 'ERFC.PRECISE', takes: ['number'], errors: 'passed',
  calculate: (_, x) => errorBeyond(x),
})
