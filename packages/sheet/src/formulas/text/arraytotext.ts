import { defineFunction } from '../../values/define-function.ts'
import { renderedValue } from '../../values/rendered-value.ts'
import { longestText } from '../../values/text-length.ts'
import { failures } from '../../values/value.ts'

export const arraytotext = defineFunction({
  name: 'ARRAYTOTEXT', takes: ['array', 'number??'], errors: 'swallowed',
  calculate: (desk, input, format = 0) => {
    if (format !== 0 && format !== 1) return failures.value
    const strict = format === 1, { rows, columns } = input
    let size = strict ? rows * columns + 1 : (rows * columns - 1) * 2
    if (size > longestText) return failures.value
    const parts: string[] = []
    for (let row = 0; row < rows; row++) {
      desk.spend(columns)
      for (let column = 0; column < columns; column++) {
        const text = renderedValue(input.at(row, column), strict)
        size += text.length
        if (size > longestText) return failures.value
        if (parts.length > 0) parts.push(strict ? column === 0 ? ';' : ',' : ', ')
        parts.push(text)
      }
    }
    const joined = parts.join('')
    return strict ? '{' + joined + '}' : joined
  },
})
