import { describe, expect, it } from 'vitest'
import { readKeyed } from '../changing/typed-text.ts'
import { withPercentSign } from './percent-sign.ts'

const typedInto = (format: string, keys: string): { readonly seen: string; readonly kept: unknown } => {
  let field = { text: '', from: 0, to: 0 }
  for (const key of keys) {
    const to = field.to + (key === '⌫' ? -1 : 1), text = field.text.slice(0, key === '⌫' ? to : field.from) + (key === '⌫' ? '' : key) + field.text.slice(field.to)
    field = withPercentSign(field.text, { text, from: to, to }, format)
  }
  return { seen: field.text, kept: readKeyed(field.text, { format, date1904: false, dayFirst: true, year: 2026 }).value }
}
describe('a number typed into a cell that shows percentages', () => {
  it.each([
    ['5', '5%', 0.05], ['0.5', '0.5%', 0.005], ['.5', '.5', 0.5], ['1.25', '1.25%', 0.0125], ['10', '10%', 0.1], ['-5', '-5%', -0.05], ['-0.5', '-0.5%', -0.005], ['-.5', '-.5', -0.5], ['+5', '+5%', 0.05], ['0', '0%', 0], ['1,200', '1,200%', 12],
    ['5%', '5%', 0.05], ['-5%', '-5%', -0.05], ['.5%', '.5%', 0.005],
  ])('S01 reads %s as Excel does', (keys, seen, kept) => { expect(typedInto('0.0%', keys)).toEqual({ seen, kept }) })
  it.each([['-5*A1', '=-5*A1'], ['-2+B3', '=-2+B3'], ['=A1*5', '=A1*5'], ['3/4/2026', 46_115], ['5 apples', '5 apples']])('S01 adds no sign to %s', (keys, kept) => { expect(typedInto('0%', keys)).toEqual({ seen: keys, kept }) })
  it('S01 takes 10 and .1 for the same when nobody sees a sign', () => {
    for (const text of ['10', '.1', '0.1']) expect(readKeyed(text, { format: '0%', date1904: false, dayFirst: true, year: 2026 })).toEqual({ value: 0.1 })
    expect(readKeyed('(5)', { format: '0%', date1904: false, dayFirst: true, year: 2026 })).toEqual({ value: -0.05 })
  })
  it('S01 begins again when everything was deleted', () => { expect(typedInto('0%', '5⌫-7')).toEqual({ seen: '-7%', kept: -0.07 }) })
  it.each(['General', '0.00', '0" %"', '0\\%'])('S01 leaves the number alone in a cell that shows %s', (format) => {
    expect(typedInto(format, '5')).toEqual({ seen: '5', kept: 5 })
    expect(typedInto(format, '-5')).toEqual({ seen: '-5', kept: -5 })
  })
})
