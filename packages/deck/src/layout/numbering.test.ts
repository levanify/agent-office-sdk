import { expect, it } from 'vitest'
import { numberText } from './numbering.ts'

it('F03 writes the number itself where Roman numerals would run beyond any list [cap:SL-12]', () => {
  expect(numberText('romanUcPeriod', 1999).text).toBe('MCMXCIX.')
  expect(numberText('romanLcPeriod', 100_000_000).text).toBe('100000000.')
})
