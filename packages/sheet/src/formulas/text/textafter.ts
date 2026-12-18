import { defineFunction } from '../../values/define-function.ts'
import { chosenCut, delimitersIn } from '../../values/delimiters.ts'
import { LeftOut, failures } from '../../values/value.ts'

export const textafter = defineFunction({
  name: 'TEXTAFTER', takes: ['text', 'arrays', 'number??', 'truth?', 'truth?', 'later?'], errors: 'swallowed',
  calculate: (desk, text, given, instance = 1, anyCase = false, endCounts = false, instead) => {
    const delimiters = delimitersIn(desk, given), which = Math.trunc(instance)
    if ('error' in delimiters) return delimiters
    if (text === '') return ''
    if (which === 0 || Math.abs(which) > text.length) return failures.value
    const cut = chosenCut(desk, text, delimiters, { which, anyCase, endCounts })
    if (cut !== undefined) return text.slice(cut.at + cut.length)
    const other = instead?.() ?? failures.missing
    return other instanceof LeftOut ? failures.missing : other
  },
})
