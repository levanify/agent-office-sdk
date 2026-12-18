import { defineFunction } from '../../values/define-function.ts'

export const clean = defineFunction({ name: 'CLEAN', takes: ['text'], errors: 'passed', calculate: (_, text) => Array.from(text).filter((c) => c >= ' ').join('') })
