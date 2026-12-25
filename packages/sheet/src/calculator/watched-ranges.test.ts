import { expect, it } from 'vitest'
import { WatchedRange } from './watched-ranges.ts'
import { LineRanges } from './line-ranges.ts'
import { Range } from '../values/value.ts'
import { worked } from './worked-workbook.ts'

it('T06 recalculates formulas over areas of every shape when one cell in them changes', () => {
  const book = worked({
    J1: '=SUM(A3:C4)',
    J2: '=SUM(5:5)',
    J3: '=SUM(D:D)',
    J4: '=SUM(A6:XFD200)',
    J5: '=SUM(E6:F90000)',
    L300: '=SUM(A400:XFD1048576)',
  })
  book.type({ B4: 1, XFD5: 2, D900000: 4, ZZ150: 8, E80000: 16, XFA1000000: 32 })
  expect(book.values('J1', 'J2', 'J3', 'J4', 'J5', 'L300')).toEqual([1, 18, 4, 8, 16, 52])
  book.type({ B4: null, XFD5: 3, D900000: 5, ZZ150: 9, E80000: 17, XFA1000000: 33 })
  expect(book.values('J1', 'J2', 'J3', 'J4', 'J5', 'L300')).toEqual([0, 20, 5, 9, 17, 55])
})

it('T06 finds every part of a row that holds a column, once in each pass', () => {
  const line = new LineRanges({ from: (w) => w.range.fromColumn, to: (w) => w.range.toColumn }),
    parts = Array.from({ length: 300 }, (_, i) => {
      const from = 1 + ((i * 7919) % 1_500)
      return new WatchedRange(
        new Range(1, 1, from, 1, Math.min(16_384, from + ((i * 104_729) % (i % 3 === 0 ? 9_000 : 40)))),
      )
    })
  for (const part of parts) line.add(part)
  let round = 0
  for (const places of [[1], [1_500, 3], [16_384], [700, 701, 5_000], Array.from({ length: 2_000 }, (_, i) => i + 1)]) {
    const found: WatchedRange[] = []
    round++
    for (const place of places) line.over(place, round, (part) => found.push(part))
    const holds = parts.filter(({ range }) => places.some((p) => p >= range.fromColumn && p <= range.toColumn))
    expect(new Set(found)).toEqual(new Set(holds))
    expect(found).toHaveLength(holds.length)
  }
})
