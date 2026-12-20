import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const unichar = defineFunction({
  name: 'UNICHAR', takes: ['number'], errors: 'passed',
  calculate: (_, number) => {
    const point = Math.trunc(number)
    if (point < 1 || point > 0x10ffff) return failures.value
    const character = String.fromCodePoint(point)
    return character.isWellFormed() ? character : failures.missing
  },
})
