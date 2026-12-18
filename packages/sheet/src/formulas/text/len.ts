import { defineFunction } from '../../values/define-function.ts'

export const len = defineFunction({ name: 'LEN', takes: ['text'], errors: 'passed', calculate: (_, text) => text.length })
