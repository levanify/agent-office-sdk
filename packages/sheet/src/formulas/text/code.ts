import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { firstOfThese, macLetters, windowsLetters } from '../../values/character-sets.data.ts'

const question = 63, mayLookAlike = 0x2500
export const code = defineFunction({
  name: 'CODE', takes: ['text'], errors: 'passed', asks: ['character set'],
  calculate: (desk, text) => {
    if (text === '') return failures.value
    const own = text.charCodeAt(0), at = (desk.macRoman ? macLetters : windowsLetters).indexOf(text.charAt(0))
    if (at >= 0) return firstOfThese + at
    if (desk.macRoman) return own < firstOfThese ? own : '_'.charCodeAt(0)
    return own < firstOfThese || own >= 160 && own < 256 ? own : own < mayLookAlike ? desk.onlyExcelKnows() : question
  },
})
