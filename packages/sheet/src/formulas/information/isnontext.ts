import { defineFunction } from '../../values/define-function.ts'

export const isnontext = defineFunction({ name: 'ISNONTEXT', takes: ['value'], errors: 'swallowed', calculate: (_, value) => typeof value !== 'string' })
