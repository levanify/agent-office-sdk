import { defineFunction } from '../../values/define-function.ts'
import { textsIn } from '../../values/joining.ts'
import { toText } from '../../values/reading.ts'
import { fitting, longestText } from '../../values/text-length.ts'
import { failures, isFailure } from '../../values/value.ts'

export const textjoin = defineFunction({
  name: 'TEXTJOIN', takes: ['arrays', 'truth', 'arrays*'], least: 3, errors: 'passed',
  calculate: (desk, between, skips, inputs) => {
    const delimiters: string[] = []
    for (const value of desk.block(between).values) { if (isFailure(value)) return value; delimiters.push(toText(value)) }
    const found = textsIn(desk, inputs, skips ? 'left out' : 'kept')
    if ('error' in found) return found
    const longest = delimiters.reduce((most, d) => Math.max(most, d.length), 0), texts = found.flatMap((f) => longest === 0 ? f.texts : [...f.texts, ...Array.from({ length: Math.min(f.blanksAfter, longestText * delimiters.length + 1) }, () => '')])
    if (longest > 0 && texts.length > longestText * delimiters.length) return failures.value
    return fitting(texts.map((text, i) => i === 0 ? text : `${delimiters[(i - 1) % delimiters.length] ?? ''}${text}`).join(''))
  },
})
