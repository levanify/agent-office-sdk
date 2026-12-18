import { defineFunction } from '../../values/define-function.ts'

export const not = defineFunction({ name: 'NOT', takes: ['truth'], errors: 'passed', calculate: (_, truth) => !truth })
