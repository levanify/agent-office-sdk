import { logarithm10 } from '@office/core'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const log10 = defineFunction({ name: 'LOG10', takes: ['number'], errors: 'passed', calculate: (_, x) => (x <= 0 ? failures.number : logarithm10(x)) })
