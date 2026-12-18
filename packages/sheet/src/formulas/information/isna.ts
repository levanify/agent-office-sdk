import { defineFunction } from '../../values/define-function.ts'
import { codeOf } from '../../values/value.ts'

export const isna = defineFunction({ name: 'ISNA', takes: ['value'], errors: 'swallowed', calculate: (_, value) => codeOf(value) === '#N/A' })
