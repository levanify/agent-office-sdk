import { Schema } from 'effect'
import { readFile } from 'node:fs/promises'
import { loadFonts, type FontBook } from '@office/draw'
import { beforeAll, expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { columnKey, rowKey } from '../model/ids.ts'
import { plainStyle } from '../model/style.ts'
import { FormatRule } from '../model/sheet-parts.ts'
import { SheetMetrics } from './sheet-metrics.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
})
const scale = (id: string, column: number, rows: number): FormatRule =>
  Schema.decodeUnknownSync(FormatRule)({
    id,
    kind: 'colorScale',
    priority: 1,
    stop: false,
    formulas: [],
    areas: [{ fromRow: rowKey(1), toRow: rowKey(rows), fromColumn: columnKey(column), toColumn: columnKey(column) }],
    stops: [
      { at: 'min', colour: { rgb: '#000000' } },
      { at: 'max', colour: { rgb: '#FFFFFF' } },
    ],
  })
function made(rows: number) {
  const book = writtenWorkbook({ sheets: { One: { A1: 1 } } }),
    [sheet] = book.sheets
  if (sheet === undefined) throw new Error('No sheet')
  const put = (row: number, column: number, typed: number | undefined): void => {
    book.putCell(
      sheet.id,
      rowKey(row),
      columnKey(column),
      typed === undefined
        ? undefined
        : { typed, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined, style: 0 },
    )
  }
  for (let row = 1; row <= rows; row++) {
    put(row, 2, row)
    put(row, 4, row)
  }
  book.putPart(sheet.id, 'formatRules', [scale('e_1', 4, rows)])
  const coloursIn = (metrics: SheetMetrics, shown: number): readonly unknown[] =>
    Array.from({ length: shown }, (_, r) =>
      [2, 3, 4, 5].map(
        (column) => metrics.dress.rules.at(r + 1, column, metrics.cellAt(r + 1, column), plainStyle())?.style.fill,
      ),
    )
  return { book, sheet, put, metrics: new SheetMetrics(book, sheet, fonts), coloursIn }
}

it('S14 colours follow the values through every kind of change, as if they were worked out anew', () => {
  const { book, sheet, put, metrics, coloursIn } = made(8),
    { id } = sheet
  coloursIn(metrics, 12)
  const steps: readonly (readonly [string, () => void])[] = [
    [
      'a value beside the rule',
      () => {
        put(2, 2, 900)
      },
    ],
    [
      'a new highest value',
      () => {
        put(3, 4, 900)
      },
    ],
    [
      'it goes',
      () => {
        put(3, 4, undefined)
      },
    ],
    [
      'two changes at once',
      () => {
        put(1, 2, 5)
        put(8, 4, -50)
      },
    ],
    [
      'a row before them',
      () => {
        book.insertRows(id, rowKey(2), [{ first: rowKey(2_000_000), count: rowKey(1) }])
      },
    ],
    [
      'a value in the new row',
      () => {
        put(2_000_000, 4, 77)
      },
    ],
    [
      'a column before them',
      () => {
        book.insertColumns(id, columnKey(3), [{ first: columnKey(20_000), count: columnKey(1) }])
      },
    ],
    [
      'a value in the column that moved',
      () => {
        put(5, 4, 1_000)
      },
    ],
    [
      'another rule',
      () => {
        book.putPart(id, 'formatRules', [scale('e_2', 2, 8)])
      },
    ],
    [
      'a value under the old rule',
      () => {
        put(6, 4, 3_000)
      },
    ],
    [
      'the first rule again',
      () => {
        book.putPart(id, 'formatRules', [scale('e_1', 4, 8)])
      },
    ],
  ]
  for (const [what, go] of steps) {
    go()
    metrics.changed()
    expect(coloursIn(metrics, 12), what).toEqual(coloursIn(new SheetMetrics(book, sheet, fonts), 12))
  }
})

it('S14 N15 a change beside a colour scale of 200,000 rows does not read the scale again', () => {
  const { book, sheet, put, metrics, coloursIn } = made(200_000),
    took: number[] = []
  coloursIn(metrics, 40)
  for (let i = 0; i < 21; i++) {
    const start = performance.now()
    put(i + 1, 2, -i)
    metrics.changed()
    coloursIn(metrics, 40)
    took.push(performance.now() - start)
  }
  const start = performance.now()
  coloursIn(new SheetMetrics(book, sheet, fonts), 40)
  const whole = performance.now() - start
  process.stdout.write(
    `a change beside a colour scale: ${(took.toSorted((a, b) => a - b)[10] ?? 0).toFixed(1)} ms, everything anew: ${whole.toFixed(0)} ms\n`,
  )
  expect((took.toSorted((a, b) => a - b)[10] ?? 0) * 10).toBeLessThan(whole)
})
