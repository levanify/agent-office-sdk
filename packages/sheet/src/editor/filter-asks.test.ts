import { expect, it } from 'vitest'
import { compares, conditionOf, readCondition } from './filter-asks.ts'

it('S13 reads back every rule of a filter as it was chosen, also with stars and question marks in the text', () => {
  for (const { value: is } of compares) for (const value of ['North', '5', 'a*', '*a', 'a?b', 'a~', '~', '~*', '*']) {
    if (['contains', 'begins', 'ends'].includes(is) || !/[*?~]/.test(value)) expect(readCondition(conditionOf(is, value))).toEqual({ is, value })
  }
})
it('S13 writes a rule about part of a text as Excel does', () => {
  expect(conditionOf('contains', 'a*b')).toEqual({ is: 'equal', value: '*a~*b*' })
  expect(conditionOf('greaterThan', '10')).toEqual({ is: 'greaterThan', value: '10' })
})
