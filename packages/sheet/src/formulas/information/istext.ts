import { defineFunction } from '../../values/define-function.ts'

export const istext = defineFunction({ name: 'ISTEXT', takes: ['value'], errors: 'swallowed', calculate: (_, value) => typeof value === 'string' })
