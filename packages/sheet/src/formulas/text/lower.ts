import { lower as lowerText } from '@office/draw'
import { defineFunction } from '../../values/define-function.ts'

export const lower = defineFunction({ name: 'LOWER', takes: ['text'], errors: 'passed', calculate: (_, text) => lowerText(text) })
