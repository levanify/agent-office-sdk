import { defineFunction } from '../../values/define-function.ts'
import { Range, Several } from '../../values/value.ts'

export const isref = defineFunction({ name: 'ISREF', takes: ['values'], errors: 'swallowed', calculate: (_, value) => value instanceof Range || value instanceof Several })
