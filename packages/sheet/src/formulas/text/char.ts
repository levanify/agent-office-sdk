import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { firstOfThese, macLetters, windowsLetters } from '../../values/character-sets.data.ts'

export const char = defineFunction({
  name: 'CHAR', takes: ['number'], errors: 'passed', asks: ['character set'],
  calculate: (desk, given) => { const code = Math.trunc(given); return code < 1 || code > 255 ? failures.value : (desk.macRoman ? macLetters : windowsLetters)[code - firstOfThese] ?? String.fromCharCode(code) },
})
