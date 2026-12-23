import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

const given = {
  A1: 5,
  A2: '5',
  A3: ' 5',
  A4: '5.0',
  A5: '500%',
  A6: 6,
  A7: true,
  A8: 46387,
  A9: '2026-12-31',
  ...Object.fromEntries(Array.from({ length: 10 }, (_, row) => ['B' + (row + 1), 2 ** row])),
}

it('N07 counts text that reads as the number as different from it, as Excel does [cap:FN-COUNTIF] [cap:FN-SUMIF] [cap:FN-AVERAGEIF] [cap:FN-COUNTIFS] [cap:FN-SUMIFS] [cap:FN-MAXIFS]', () => {
  const book = worked({
    ...given,
    D1: '=COUNTIF(A1:A10,"<>5")',
    D2: '=SUMIF(A1:A10,"<>5",B1:B10)',
    D3: '=COUNTIFS(A1:A10,"<>5",B1:B10,">1")',
    D4: '=SUMIFS(B1:B10,A1:A10,"<>5")',
    D5: '=AVERAGEIF(A1:A10,"<>5",B1:B10)',
    D6: '=MAXIFS(B1:B10,A1:A10,"<>5")',
    D7: '=SUMIF(A1:A10,"<>2026-12-31",B1:B10)',
  })
  expect(book.values('D1', 'D2', 'D3', 'D4', 'D5', 'D6', 'D7')).toEqual([9, 1022, 9, 1022, 1022 / 9, 512, 895])
})

it('N07 still finds text that reads as the number when it is asked for [cap:FN-SUMIF]', () => {
  const book = worked({
    ...given,
    D1: '=SUMIF(A1:A10,5,B1:B10)',
    D2: '=SUMIF(A1:A10,"=5",B1:B10)',
    D3: '=SUMIF(A1:A10,"2026-12-31",B1:B10)',
  })
  expect(book.values('D1', 'D2', 'D3')).toEqual([31, 31, 384])
})
