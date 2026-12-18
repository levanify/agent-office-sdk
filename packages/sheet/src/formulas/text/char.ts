import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { firstOfThese, windowsLetters } from '../../values/windows-letters.data.ts'

export const char = defineFunction({
  name: 'CHAR', takes: ['number'], errors: 'passed',
  calculate: (_, given) => { const code = Math.trunc(given); return code < 1 || code > 255 ? failures.value : windowsLetters[code - firstOfThese] ?? String.fromCharCode(code) },
})
