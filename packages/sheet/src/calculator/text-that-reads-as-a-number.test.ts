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

it('N07 applies the same rule to records and averages [cap:FN-DSUM] [cap:FN-DCOUNT] [cap:FN-AVERAGEIFS] [cap:FN-MINIFS]', () => {
  const book = worked({
    A1: 'Key',
    B1: 'Value',
    ...Object.fromEntries(
      [5, '5', ' 5', '500%', 6, true, 'TRUE'].flatMap((key, n) => [
        ['A' + (n + 2), key],
        ['B' + (n + 2), 2 ** n],
      ]),
    ),
    B9: 128,
    D1: 'Key',
    D2: '<>5',
    E1: 'Key',
    E2: '="=5"',
    F1: '=DSUM(A1:B9,2,D1:D2)',
    F2: '=DCOUNT(A1:B9,2,D1:D2)',
    F3: '=DSUM(A1:B9,2,E1:E2)',
    F4: '=AVERAGEIFS(B2:B9,A2:A9,"<>5")',
    F5: '=MINIFS(B2:B9,A2:A9,"<>5")',
  })
  expect(book.values('F1', 'F2', 'F3', 'F4', 'F5')).toEqual([254, 7, 15, 254 / 7, 2])
})
