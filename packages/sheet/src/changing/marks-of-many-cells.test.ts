import { describe, expect, it } from 'vitest'
import { placeFrom } from '@office/core'
import { markOf, marks } from '../read/marks.ts'
import { placeAt } from '../read/places.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'

const shapes = {
  'numbers in every cell': (row: number) => Array.from({ length: 20 }, (_, i) => row * i),
  'a unit in every row': (row: number) => ['USD m', row, `${row}%`],
  'a list of texts': (row: number) => [`Remark ${row} about 5%`],
  'a running total in every row': (row: number) => [...Array.from({ length: 15 }, () => null), row, `=SUM($P$1:$P$${row + 1})`, `=COUNT($P$1:$P$${row + 1})`],
  'headings and numbers in turns': (row: number) => (row % 2 === 0 ? ['Year', 'USD m'] : [1.5, 2.5]),
} as const
describe('marks of very many cells', () => {
  it.each(Object.entries(shapes))('V11 takes no more than a moment for %s', (_name, line) => {
    const file = openSheet(calculated()), rows = 20_000
    done(file.request([{ edit: 'addSheet', name: 'Many' }], contextOf(), atNine))
    done(file.request([{ edit: 'setCells', at: 'Many!A1', values: Array.from({ length: rows }, (_, row) => line(row)) }], contextOf(), atNine))
    file.settle(atNine)
    const place = placeAt(file.reader, `Many!A1:T${rows}`), from = performance.now(), mark = markOf(file.reader, placeFrom(place ?? ''))
    expect(mark).toMatch(/\|.{21}$/)
    expect(performance.now() - from).toBeLessThan(20_000)
    const each = performance.now(), markNow = marks(file.reader)
    for (let row = 1; row <= 500; row++) expect(markNow(placeFrom(placeAt(file.reader, `Many!A${row * 40}`) ?? ''))).toBeDefined()
    expect(performance.now() - each).toBeLessThan(20_000)
  }, 400_000)
})
