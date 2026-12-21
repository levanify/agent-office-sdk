import { defineFunction } from '../../values/define-function.ts'
import { textsIn } from '../../values/joining.ts'
import { toText } from '../../values/reading.ts'
import { longestText } from '../../values/text-length.ts'
import { failures, isFailure } from '../../values/value.ts'

export const textjoin = defineFunction({
  name: 'TEXTJOIN',
  takes: ['arrays', 'truth', 'arrays*'],
  least: 3,
  errors: 'passed',
  calculate: (desk, between, skips, inputs) => {
    const separators = desk.block(between)
    const { rows, columns, filled } = separators
    const beforeRest =
      isFailure(filled.rest) && filled.columns < columns ? filled.values.slice(0, filled.columns) : filled.values
    const error = beforeRest.find(isFailure) ?? filled.rest
    if (isFailure(error)) return error
    const found = textsIn(desk, inputs, skips ? 'left out' : 'kept')
    if ('error' in found) return found
    if (toText(filled.rest) === '' && filled.values.every((value) => toText(value) === ''))
      return found.map(({ texts }) => texts.join('')).join('')
    let result = '',
      count = 0
    for (const { texts, blanksAfter } of found) {
      for (let i = 0; i < texts.length + blanksAfter; i++) {
        desk.spend(1)
        if (count > 0) {
          const at = (count - 1) % (rows * columns)
          result += toText(separators.at(Math.floor(at / columns), at % columns))
        }
        result += texts[i] ?? ''
        if (result.length > longestText) return failures.value
        count++
      }
    }
    return result
  },
})
