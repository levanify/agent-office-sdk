import { defineFunction } from '../../values/define-function.ts'

export const pi = defineFunction({ name: 'PI', takes: [], errors: 'passed', calculate: () => Math.PI })
