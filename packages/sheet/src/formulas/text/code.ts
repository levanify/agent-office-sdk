import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { firstOfThese, windowsLetters } from '../../values/windows-letters.data.ts'

const question = 63, mayLookAlike = 0x2500
export const code = defineFunction({
  name: 'CODE', takes: ['text'], errors: 'passed',
  calculate: (desk, text) => {
    if (text === '') return failures.value
    const own = text.charCodeAt(0), at = windowsLetters.indexOf(text.charAt(0))
    if (at >= 0) return firstOfThese + at
    return own < firstOfThese || own >= 160 && own < 256 ? own : own < mayLookAlike ? desk.onlyExcelKnows() : question
  },
})
