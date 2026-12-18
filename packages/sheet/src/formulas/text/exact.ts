import { defineFunction } from '../../values/define-function.ts'

export const exact = defineFunction({ name: 'EXACT', takes: ['text', 'text'], errors: 'passed', calculate: (_, a, b) => a === b })
