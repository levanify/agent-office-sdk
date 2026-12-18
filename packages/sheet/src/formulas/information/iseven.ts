import { defineFunction } from '../../values/define-function.ts'

export const iseven = defineFunction({ name: 'ISEVEN', takes: ['strict'], errors: 'passed', calculate: (_, x) => Math.abs(Math.trunc(x)) % 2 === 0 })
