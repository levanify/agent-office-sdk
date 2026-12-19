import { appendFileSync } from 'node:fs'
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
const workedSince = (from: NodeJS.CpuUsage): number => process.cpuUsage(from).user / 1_000
describe('marks of very many cells', () => {
  it.each(Object.entries(shapes))('V11 takes no more than a moment for %s', (_name, line) => {
    const file = openSheet(calculated()), rows = 20_000
    done(file.request([{ edit: 'addSheet', name: 'Many' }], contextOf(), atNine))
    done(file.request([{ edit: 'setCells', at: 'Many!A1', values: Array.from({ length: rows }, (_, row) => line(row)) }], contextOf(), atNine))
    file.settle(atNine)
    const place = placeAt(file.reader, `Many!A1:T${rows}`), from = process.cpuUsage(), mark = markOf(file.reader, placeFrom(place ?? ''))
    expect(mark).toMatch(/^[^|]+\|[0-9a-z]{21}\|[0-9a-z]{21}\.[0-9a-z]{21}$/)
    appendFileSync('/private/tmp/claude-501/s/267553163435/scratchpad/doc-text/marks.txt', `${_name} range ${workedSince(from)} ms\n`)
    expect(workedSince(from)).toBeLessThan(20_000)
    const each = process.cpuUsage(), markNow = marks(file.reader)
    for (let row = 1; row <= 500; row++) expect(markNow(placeFrom(placeAt(file.reader, `Many!A${row * 40}`) ?? ''))).toBeDefined()
    appendFileSync('/private/tmp/claude-501/s/267553163435/scratchpad/doc-text/marks.txt', `${_name} 500 cells ${workedSince(each)} ms\n`)
    expect(workedSince(each)).toBeLessThan(20_000)
  }, 400_000)
  it('L03 says the same of cells that were deleted and came back, however their rows and columns are kept', () => {
    const file = openSheet(calculated())
    done(file.request([{ edit: 'addSheet', name: 'Back' }, { edit: 'setCells', at: 'Back!A1', values: Array.from({ length: 12 }, (_, row) => Array.from({ length: 12 }, (_2, column) => row * column + 1)) }], contextOf(), atNine))
    const places = ['Back!2:3', 'Back!B:C', 'Back!A1:L12', 'Back!A2:L2', 'Back!C3'].map((address) => placeFrom(placeAt(file.reader, address) ?? '')), was = places.map((place) => markOf(file.reader, place))
    for (const gone of [{ edit: 'deleteRows', rows: 'Back!2:3' }, { edit: 'deleteColumns', columns: 'Back!B:C' }, { edit: 'clearCells', range: 'Back!A2:L4' }]) {
      file.takeBack(done(file.request([gone], contextOf(), atNine)))
      expect(places.map((place) => markOf(file.reader, place)), gone.edit).toEqual(was)
    }
  })
})
