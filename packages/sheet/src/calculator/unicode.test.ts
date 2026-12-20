import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 emits a scalar and distinguishes out of range numbers from surrogates [cap:FN-UNICHAR]', () => {
  const points = [32, 66.7, 8364, 55295, 57344, 128640, 1114111, -1, 0, 55296, 57343, 1114112]
  expect(points.map((point) => resultOfFormula('UNICHAR(' + String(point) + ')'))).toEqual([
    ' ', 'B', '€', '\ud7ff', '\ue000', '🚀', '\u{10ffff}', '#VALUE!', '#VALUE!', '#N/A', '#N/A', '#VALUE!',
  ])
  expect(resultOfFormula('UNICHAR(1/0)')).toBe('#DIV/0!')
  expect(resultOfFormula('UNICHAR()')).toBe('#VALUE!')
})

it('N05 reads one code point without folding combining characters or exposing lone surrogates [cap:FN-UNICODE]', () => {
  const book = worked({ A1: '🚀X', A2: 'e\u0301', A3: '\ud800', A4: '\udfff', A5: '中',
    B1: '=UNICODE(A1)', B2: '=UNICODE(A2)', B3: '=UNICODE(A3)', B4: '=UNICODE(A4)', B5: '=UNICODE(A5)' })
  expect(book.values('B1', 'B2', 'B3', 'B4', 'B5')).toEqual([128640, 101, '#VALUE!', '#VALUE!', 20013])
  expect(resultOfFormula('UNICODE("")')).toBe('#VALUE!')
  expect(resultOfFormula('UNICODE(#REF!)')).toBe('#REF!')
  expect(resultOfFormula('UNICODE("A","B")')).toBe('#VALUE!')
})
