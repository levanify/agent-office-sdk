import { defineFunction } from '../../values/define-function.ts'

export const sign = defineFunction({ name: 'SIGN', takes: ['number'], errors: 'passed', calculate: (_, x) => Math.sign(x) })
