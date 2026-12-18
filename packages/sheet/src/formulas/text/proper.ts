import { proper as properText } from '@office/draw'
import { defineFunction } from '../../values/define-function.ts'

export const proper = defineFunction({ name: 'PROPER', takes: ['text'], errors: 'passed', calculate: (_, text) => properText(text) })
