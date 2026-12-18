import { defineFunction } from '../../values/define-function.ts'

export const islogical = defineFunction({ name: 'ISLOGICAL', takes: ['value'], errors: 'swallowed', calculate: (_, value) => typeof value === 'boolean' })
