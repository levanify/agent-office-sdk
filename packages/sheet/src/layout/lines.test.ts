import { describe, expect, it } from 'vitest'
import { Lines } from './lines.ts'

const lines = new Lines(1_048_576, 15, [{ at: 3, size: 0 }, { at: 4, size: 0 }, { at: 5, size: 0 }, { at: 7, size: 30 }, { at: 1_048_576, size: 40 }])
describe('where rows and columns stand', () => {
  it('R01 finds the place of a row, past hidden rows and a taller one', () => {
    expect([1, 3, 5, 6, 7, 8, 1_048_576].map(lines.start)).toEqual([0, 30, 30, 30, 45, 75, 1_048_572 * 15 + 15])
    expect(lines.total).toBe(lines.start(1_048_576) + 40)
  })
  it('R01 finds the row at any height, and gives back every row it placed', () => {
    for (const row of [1, 2, 6, 7, 8, 500, 99_999, 1_048_575, 1_048_576]) {
      expect(lines.at(lines.start(row))).toBe(row)
      expect(lines.at(lines.end(row) - 0.01)).toBe(row)
    }
    expect([lines.at(-5), lines.at(1e12)]).toEqual([1, 1_048_576])
  })
  it('R01 leaves hidden rows out of what is seen', () => {
    expect(lines.between(0, 60)).toEqual([1, 2, 6, 7])
    expect(lines.between(31, 46)).toEqual([6, 7])
    expect(lines.between(20, 20)).toEqual([])
    expect([lines.shownFrom(3), lines.shownFrom(6), lines.shownFrom(4)]).toEqual([6, 6, 6])
  })
  it('R01 crosses a hundred thousand hidden rows at once', () => {
    const hidden = new Lines(1_048_576, 15, Array.from({ length: 100_000 }, (_, i) => ({ at: i + 11, size: 0 })))
    expect(hidden.between(140, 170)).toEqual([10, 100_011, 100_012])
  })
})
