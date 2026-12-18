import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const quotient = defineFunction({ name: 'QUOTIENT', takes: ['strict', 'strict'], errors: 'passed', calculate: (_, x, by) => (by === 0 ? failures.zero : Math.trunc(x / by)) })
