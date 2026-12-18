import { defineFunction } from '../../values/define-function.ts'

export const trim = defineFunction({ name: 'TRIM', takes: ['text'], errors: 'passed', calculate: (_, text) => text.split(' ').filter((word) => word !== '').join(' ') })
