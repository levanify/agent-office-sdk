import { defineFunction } from '../../values/define-function.ts'
import { shiftWord } from '../../values/binary-words.ts'

export const bitlshift = defineFunction({
  name: 'BITLSHIFT', takes: ['number', 'number'], errors: 'passed',
  calculate: (_desk, number, places) => shiftWord(number, places),
})
