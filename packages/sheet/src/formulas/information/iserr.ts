import { defineFunction } from '../../values/define-function.ts'
import { codeOf, isFailure } from '../../values/value.ts'

export const iserr = defineFunction({ name: 'ISERR', takes: ['value'], errors: 'swallowed', calculate: (_, value) => isFailure(value) && codeOf(value) !== '#N/A' })
