import { expect, it } from 'vitest'
import { sheet } from '../public.ts'
import { startCalculating } from './start-calculating.ts'
import type { Cells } from './cells.ts'
import { Evaluation } from './evaluation.ts'
import { Workings } from './workings.ts'
import { writtenWorkbook } from './written-workbook.ts'

const opened = () => writtenWorkbook({ sheets: { S: { A1: 2, A2: 3, B1: '=SUM(A1:A2)', C1: '=B1*2' } } })
const held = (cells: Cells) => [cells.all.length, cells.grid(0)?.at(1, 1) ?? 0, cells.at(0, 1, 1)?.value]
it('T02 empties the old cells of a workbook before it reads the new ones, so that they never stand in memory twice [cap:WORK-H1]', () => {
  const book = opened(),
    { cells, desk } = startCalculating(book).workings,
    before = held(cells),
    whileReading: number[] = [],
    { sheets } = book
  Object.defineProperty(book, 'sheets', {
    get: () => {
      whileReading.push(cells.all.length)
      return sheets
    },
  })
  const again = new Workings(book, new Evaluation(book.calculation), undefined, desk)
  expect([before, held(cells), held(again.cells)]).toEqual([
    [2, -1, 2],
    [0, 0, undefined],
    [2, -1, 2],
  ])
  expect(whileReading.length).toBeGreaterThan(0)
  expect(new Set(whileReading)).toEqual(new Set([0]))
})
it('T02 empties the calculated cells of a workbook that is closed, also after it was calculated anew [cap:WORK-H1]', () => {
  const book = opened(),
    calculator = startCalculating(book),
    first = calculator.workings.cells
  calculator.fallBehind({ ...book.touched, everything: true }, [], [], false)
  const { cells } = calculator.workings
  expect([cells === first, held(first), held(cells)]).toEqual([false, [0, 0, undefined], [2, -1, 2]])
  sheet.close?.(book)
  expect([held(cells), book.sheets]).toEqual([[0, 0, undefined], []])
})
