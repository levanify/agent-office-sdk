import { logarithm } from '@office/core'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const ln = defineFunction({ name: 'LN', takes: ['number'], errors: 'passed', calculate: (_, x) => (x <= 0 ? failures.number : logarithm(x)) })
