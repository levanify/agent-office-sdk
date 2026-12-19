import { power } from '@office/core'
import { defineFunction } from '../../values/define-function.ts'
import { numberIn } from '../../values/typed-number.ts'
import { failures } from '../../values/value.ts'

export const numbervalue = defineFunction({
  name: 'NUMBERVALUE', takes: ['text', 'text??', 'text??'], errors: 'passed',
  calculate: (desk, given, pointGiven, groupGiven) => {
    const point = (pointGiven ?? '.').charAt(0), group = groupGiven === undefined ? point === ',' ? undefined : ',' : groupGiven.charAt(0), text = given.replaceAll(/\s/g, '')
    if (point === '' || group === '' || point === group) return failures.value
    const signs = /(?<!%)%+$/.exec(text)?.[0].length ?? 0, digits = text.slice(0, text.length - signs), at = digits.indexOf(point), whole = at < 0 ? digits : digits.slice(0, at), rest = at < 0 ? '' : digits.slice(at + 1)
    if (text === '') return 0
    const plain = `${group === undefined ? whole : whole.replaceAll(group, '')}${at < 0 ? '' : `.${rest}`}`
    const other = (): number | undefined => pointGiven === undefined && groupGiven === undefined ? numberIn(given, { date1904: desk.date1904 }) : undefined
    return /^[+-]?(\d+(\.\d*)?|\.\d+)(e[+-]?\d+)?$/i.test(plain) ? Number(plain) / power(100, signs) : other() ?? failures.value
  },
})
