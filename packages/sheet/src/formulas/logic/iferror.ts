import { defineFunction } from '../../values/define-function.ts'
import { isFailure } from '../../values/value.ts'

export const iferror = defineFunction({ name: 'IFERROR', takes: ['value', 'later'], errors: 'swallowed', calculate: (_, value, instead) => (isFailure(value) ? instead() : value) })
