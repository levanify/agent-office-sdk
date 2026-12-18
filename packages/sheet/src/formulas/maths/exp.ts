import { exponent } from '@office/core'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const exp = defineFunction({ name: 'EXP', takes: ['number'], errors: 'passed', calculate: (_, x) => { const result = exponent(x); return Number.isFinite(result) ? result : failures.number } })
