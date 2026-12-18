import { defineFunction } from '../../values/define-function.ts'

export const isblank = defineFunction({ name: 'ISBLANK', takes: ['value'], errors: 'swallowed', calculate: (_, value) => value === null })
