import { defineFunction } from '../../values/define-function.ts'

export const isnumber = defineFunction({ name: 'ISNUMBER', takes: ['value'], errors: 'swallowed', calculate: (_, value) => typeof value === 'number' })
