import { defineFunction } from '../../values/define-function.ts'
import { digits15 } from '../../model/digits.ts'

export const isodd = defineFunction({ name: 'ISODD', takes: ['strict'], errors: 'passed', calculate: (_, x) => Math.abs(Math.trunc(digits15(x))) % 2 === 1 })
