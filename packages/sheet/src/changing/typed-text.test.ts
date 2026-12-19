import { expect, it } from 'vitest'
import { readTyped, textForTyping, type Reading } from './typed-text.ts'

const general: Reading = { format: 'General', date1904: false, dayFirst: true, year: 2026 }
const cases: readonly (readonly [string, unknown, string?])[] = [
  ['', null], ['12', 12], ['-12.50', -12.5], ['1,234', 1234, '#,##0'], ['1,234.5', 1234.5, '#,##0.00'], ['12,34', '12,34'], ['(45)', -45], ['(-45)', '(-45)'], ['.5', 0.5], ['5.', 5], ['1e3', 1000, '0.00E+00'],
  ['7%', 0.07, '0%'], ['-7.25%', -0.0725, '0.00%'], ['$1,200', 1200, '$#,##0'], ['-$5.10', -5.1, '$#,##0.00'], ['20 €', 20, '#,##0 "€"'], ['1 1/2', 1.5, '# ?/?'],
  ['true', true], ['True', true], ['truely', 'truely'], ["'007", { kind: 'text', text: '007' }], ['=A1+1', '=A1+1'], ['+A1', '=+A1'], ['-A1*2', '=-A1*2'], ['=', { kind: 'text', text: '=' }], ['@sum(A1)', '=sum(A1)'],
  ['2026-12-31', 46_387, 'yyyy-mm-dd'], ['31/12/2026', 46_387, 'd/m/yyyy'], ['12/31/2026', 46_387, 'd/m/yyyy'], ['31 Dec 2026', 46_387, 'd-mmm-yy'], ['31 dec', 46_387, 'd-mmm'], ['Dec 31, 2026', 46_387, 'd-mmm-yy'], ['Dec-26', 46_382, 'd-mmm'], ['Dec 2026', 46_357, 'mmm-yy'],
  ['31/2/2026', '31/2/2026'], ['1/1/1900', 1, 'd/m/yyyy'], ['28/2/1900', 59, 'd/m/yyyy'], ['1/3/1900', 61, 'd/m/yyyy'], ['1/1/1899', '1/1/1899'], ['14:30', 14.5 / 24, 'h:mm'], ['2:30 pm', 14.5 / 24, 'h:mm AM/PM'], ['13 pm', '13 pm'], ['25:00', 25 / 24, '[h]:mm:ss'], ['9:75', '9:75'],
  ['1234567890123456', 1_234_567_890_123_450], ['-9,999,999,999,999,999', -9_999_999_999_999_990, '#,##0'], ['0.1234567890123456', 0.123456789012345], ['123456789012.3456', 123_456_789_012.345], ['0.00001234567890123456', 0.0000123456789012345], ['12345678901234567e3', 12_345_678_901_234_500_000, '0.00E+00'], ['123456789012345', 123_456_789_012_345],
  ['Revenue', 'Revenue'], [' two ', ' two '], ['12 apples', '12 apples'], ['March', 'March'], ['1/2/3/4', '1/2/3/4'], ['+', '+'], ['-', '-'], ['1.2.3', '1.2.3'],
]
for (const [text, value, format] of cases) it(`S01 reads ${JSON.stringify(text)} as Excel does`, () => {
  const typed = readTyped(text, general)
  expect(typed.value).toEqual(value)
  expect(typed.format).toBe(format)
})
it('S01 keeps a format that the cell already has, and keeps everything as text in a text cell', () => {
  expect(readTyped('7%', { ...general, format: '0.0%' })).toEqual({ value: 0.07 })
  expect(readTyped('007', { ...general, format: '@' }).value).toEqual({ kind: 'text', text: '007' })
})
it('S01 reads 3/4 by the order of the person', () => {
  expect(readTyped('3/4/2026', general).value).toBe(46_115)
  expect(readTyped('3/4/2026', { ...general, dayFirst: false })).toEqual({ value: 46_085, format: 'm/d/yyyy' })
})
it('S01 counts from 1904 when the file does', () => { expect(readTyped('2/1/1904', { ...general, date1904: true }).value).toBe(1) })
it('S01 gives back the same value after opening a cell and closing it', () => {
  for (const [value, format] of [[0.1 + 0.2, 'General'], [1 / 3, '0.00'], [46_387, 'd-mmm-yy'], [46_387.5, 'm/d/yyyy h:mm'], [0.0725, '0%'], [1e21, 'General'], [-1234.5, '#,##0'], [true, 'General'], ['007', 'General'], ['=x', 'General'], ['plain', '@'], ["'x", 'General']] as const) {
    const reading = { ...general, format }, back = readTyped(textForTyping(value, false, reading), reading).value
    const plain = typeof back === 'object' && back !== null ? back.text : back
    if (typeof value === 'number') expect(plain).toBeCloseTo(value, 12); else expect(plain).toBe(value)
  }
})
