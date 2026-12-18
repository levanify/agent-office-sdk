import { defineFunction } from '../../values/define-function.ts'

export const abs = defineFunction({ name: 'ABS', takes: ['number'], errors: 'passed', calculate: (_, x) => Math.abs(x) })
