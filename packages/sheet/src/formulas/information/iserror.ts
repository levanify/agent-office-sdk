import { defineFunction } from '../../values/define-function.ts'
import { isFailure } from '../../values/value.ts'

export const iserror = defineFunction({ name: 'ISERROR', takes: ['value'], errors: 'swallowed', calculate: (_, value) => isFailure(value) })
