import { defineFunction } from '../../values/define-function.ts'

export const isodd = defineFunction({ name: 'ISODD', takes: ['strict'], errors: 'passed', calculate: (_, x) => Math.abs(Math.trunc(x)) % 2 === 1 })
