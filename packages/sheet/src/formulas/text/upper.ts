import { upper as upperText } from '@office/draw'
import { defineFunction } from '../../values/define-function.ts'

export const upper = defineFunction({ name: 'UPPER', takes: ['text'], errors: 'passed', calculate: (_, text) => upperText(text) })
