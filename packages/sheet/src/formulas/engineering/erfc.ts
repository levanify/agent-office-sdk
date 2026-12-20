import { defineFunction } from '../../values/define-function.ts'
import { errorBeyond } from '../../values/normal.ts'

export const erfc = defineFunction({
  name: 'ERFC', takes: ['number'], errors: 'passed',
  calculate: (_, x) => errorBeyond(x),
})
