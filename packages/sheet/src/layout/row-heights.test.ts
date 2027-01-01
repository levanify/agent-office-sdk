import { Schema } from 'effect'
import { readFile } from 'node:fs/promises'
import { Amount } from '@office/core'
import { loadFonts, type FontBook } from '@office/draw'
import { beforeAll, expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { columnKey, rowKey } from '../model/ids.ts'
import { CellStyle, plainStyle } from '../model/style.ts'
import { SheetMetrics } from './sheet-metrics.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
})
const long = 'A long text that needs more than one line in a narrow column'
function made(count: number) {
  const book = writtenWorkbook({ sheets: { One: { A1: 1 } } }),
    [sheet] = book.sheets,
    plain = plainStyle()
  if (sheet === undefined) throw new Error('No sheet')
  const look = (over: object): number => book.numberOfStyle(Schema.decodeUnknownSync(CellStyle)({ ...plain, ...over })),
    wrapped = look({ alignment: { ...plain.alignment, wrap: true } }),
    big = look({ font: { ...plain.font, size: 30 } })
  const put = (row: number, typed: string | number | undefined, style = 0): void => {
    book.putCell(
      sheet.id,
      rowKey(row),
      columnKey(2),
      typed === undefined
        ? undefined
        : { typed, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined, style },
    )
  }
  for (let row = 1; row <= count; row++) put(row, row)
  const metrics = new SheetMetrics(book, sheet, fonts),
    all = (rows = 30): readonly number[] => Array.from({ length: rows }, (_, i) => metrics.rows.size(i + 1))
  const fresh = (rows = 30): readonly number[] => {
    const other = new SheetMetrics(book, sheet, fonts)
    return Array.from({ length: rows }, (_, i) => other.rows.size(i + 1))
  }
  return { book, sheet, put, wrapped, big, metrics, all, fresh }
}

it('S05 rows keep the right height through every kind of change, as if they were measured anew', () => {
  const { book, sheet, put, wrapped, big, metrics, all, fresh } = made(20),
    usual = metrics.rows.usual
  const steps: readonly (readonly [string, () => void])[] = [
    [
      'a text that wraps',
      () => {
        put(5, long, wrapped)
      },
    ],
    [
      'large letters',
      () => {
        put(7, 'Large', big)
      },
    ],
    [
      'the text goes',
      () => {
        put(5, undefined)
      },
    ],
    [
      'and comes back',
      () => {
        put(5, long, wrapped)
      },
    ],
    [
      'a wider column',
      () => {
        book.putColumnSize(sheet.id, columnKey(2), {
          size: Schema.decodeUnknownSync(Amount)(60),
          hidden: false,
          level: Schema.decodeUnknownSync(Amount)(0),
          folded: false,
          style: undefined,
        })
      },
    ],
    [
      'the usual column',
      () => {
        book.putColumnSize(sheet.id, columnKey(2), undefined)
      },
    ],
    [
      'a height of its own',
      () => {
        book.putRowSize(sheet.id, rowKey(5), {
          size: Schema.decodeUnknownSync(Amount)(90),
          hidden: false,
          level: Schema.decodeUnknownSync(Amount)(0),
          folded: false,
          style: undefined,
        })
      },
    ],
    [
      'hidden',
      () => {
        book.putRowSize(sheet.id, rowKey(5), {
          size: undefined,
          hidden: true,
          level: Schema.decodeUnknownSync(Amount)(0),
          folded: false,
          style: undefined,
        })
      },
    ],
    [
      'shown',
      () => {
        book.putRowSize(sheet.id, rowKey(5), undefined)
      },
    ],
    [
      'a row before it',
      () => {
        book.insertRows(sheet.id, rowKey(3), [{ first: rowKey(2_000_000), count: rowKey(1) }])
      },
    ],
    [
      'merged cells',
      () => {
        book.putPart(sheet.id, 'merges', [
          { fromRow: rowKey(5), toRow: rowKey(6), fromColumn: columnKey(2), toColumn: columnKey(2) },
        ])
      },
    ],
    [
      'not merged',
      () => {
        book.putPart(sheet.id, 'merges', [])
      },
    ],
    [
      'a change somewhere else',
      () => {
        put(19, 19.5)
      },
    ],
  ]
  const heights = steps.map(([what, go]) => {
    go()
    metrics.changed()
    expect(all(), what).toEqual(fresh())
    return all()
  })
  expect(heights[0]?.[4]).toBeGreaterThan(usual * 2)
  expect(heights[4]?.[4]).toBeLessThan(heights[3]?.[4] ?? 0)
  expect([heights[6]?.[4], heights[7]?.[4], heights[8]?.[4], heights[9]?.[5]]).toEqual([
    90,
    0,
    heights[0]?.[4],
    heights[0]?.[4],
  ])
  expect([heights[10]?.[5], heights[11]?.[5]]).toEqual([usual, heights[0]?.[4]])
})

it('S05 N15 one change in a sheet of 200,000 rows measures one row', () => {
  const { sheet, put, metrics, fresh } = made(200_000),
    before = metrics.rows,
    took: number[] = []
  for (let i = 0; i < 21; i++) {
    const start = performance.now()
    put(150_000 + i, i)
    metrics.changed()
    const { used } = sheet
    took.push(performance.now() - start)
    expect(used.rows).toBe(200_000)
  }
  const middle = took.toSorted((a, b) => a - b)[10] ?? 0,
    start = performance.now()
  fresh()
  const whole = performance.now() - start
  expect(sheet.filledRows.size).toBe(200_000)
  expect(metrics.rows).toBe(before)
  expect(middle * 10).toBeLessThan(whole)
})
