import { defineFunction } from '../../values/define-function.ts'

export const concatenate = defineFunction({ name: 'CONCATENATE', takes: ['text*'], least: 1, errors: 'passed', calculate: (_, texts) => texts.join('') })
