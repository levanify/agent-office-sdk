import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { openChart, shelfContext, type Chart } from '@office/draw'
import { startCalculating } from '../calculator/start-calculating.ts'
import { chartNow } from '../calculator/chart-cells.ts'
import { settleWorkbook } from '../calculator/settle.ts'
import { partIn, reopened, written } from '../file/made-file.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { emptyWorkbook, sheet as sheetType } from '../public.ts'

const context = shelfContext()
function change(book: Workbook, edit: string, input: unknown): string | undefined {
  const ready = sheetType.listed(edit)?.prepare(book, input, context),
    done = ready === undefined || isRefusal(ready) ? ready : ready.run(book)
  if (book.calculator !== undefined) settleWorkbook(book, { now: '2026-12-19T00:00:00Z', fresh: 'no' })
  return done === undefined ? 'not known' : isRefusal(done) ? done.message : undefined
}
function made(kind: string, more: object = {}): Workbook {
  const book = emptyWorkbook('Plan')
  startCalculating(book)
  expect(
    change(book, 'setCells', {
      at: 'Sheet1!A1',
      values: [
        ['', 'North', 'South'],
        ['Q1', 0.21, 0.4],
        ['Q2', 0.34, 0.5],
        ['Q3', 0.55, 0.9],
      ],
    }),
  ).toBeUndefined()
  expect(
    change(book, 'addChart', {
      on: 'Sheet1!E2',
      kind,
      name: 'Share',
      data: { range: kind === 'bridge' || kind === 'growth_line' ? 'Sheet1!A1:B4' : 'Sheet1!A1:C4' },
      ...more,
    }),
  ).toBeUndefined()
  return book
}
const chart = (book: Workbook): Chart => {
  const [drawing] = book.sheets[0]?.parts.drawings ?? [],
    files = drawing === undefined ? undefined : chartNow(book, drawing)?.files,
    read = files === undefined ? undefined : openChart(files)
  if (read?.kind !== 'editable') throw new Error('No chart')
  return read.chart
}
const formats = (book: Workbook): readonly unknown[] => {
  const { plot } = chart(book).spec
  return plot.kind === 'axes'
    ? [plot.first.y.format, ...plot.groups.flatMap((g) => g.series.map((s) => s.values.format))]
    : []
}

it('H07 follows the number format of its cells, on the axis, in the labels and in the file', () => {
  const book = made('column')
  expect(formats(book)).toEqual([{ code: 'General', linked: true }, 'General', 'General'])
  expect(change(book, 'setStyle', { range: 'Sheet1!B2:B4', numberFormat: '0.0%' })).toBeUndefined()
  expect(formats(book)).toEqual([{ code: '0.0%', linked: true }, '0.0%', 'General'])
  const text = partIn(written(book).bytes, 'xl/charts/chart1.xml')
  expect([
    text.match(/<c:formatCode>0\.0%<\/c:formatCode>/g)?.length,
    text.includes('formatCode="0.0%" sourceLinked="1"'),
  ]).toEqual([1, true])
  expect(formats(reopened(book))).toEqual(formats(book))
})
it('H07 keeps a format that was set on the axis itself', () => {
  const book = made('column')
  expect(change(book, 'setAxis', { chart: 'Sheet1!Share', axis: 'values', format: '0.000' })).toBeUndefined()
  expect(change(book, 'setStyle', { range: 'Sheet1!B2:C4', numberFormat: '0%' })).toBeUndefined()
  expect(formats(book)).toEqual([{ code: '0.000', linked: false }, '0%', '0%'])
})
it.each([
  ['bridge', '34%'],
  ['stacked_with_totals', undefined],
  ['growth_line', undefined],
] as const)('H02 H07 writes the bars and totals of %s in the new format', (kind, label) => {
  const book = made(kind, kind === 'bridge' ? { totals: [] } : {})
  expect(change(book, 'setStyle', { range: 'Sheet1!B2:C4', numberFormat: '0%' })).toBeUndefined()
  for (const now of [book, reopened(book)]) {
    const { plot } = chart(now).spec,
      lines = plot.kind === 'axes' ? plot.groups.flatMap((g) => g.series) : []
    if (label !== undefined) expect(lines.at(-1)?.labels?.cells?.texts[1]).toBe(label)
    expect(lines.filter((s) => s.labels?.cells === undefined).every((s) => s.values.format === '0%')).toBe(true)
  }
})
it('H07 goes back to a plain format when the cells do, and takes a format for one cell', () => {
  const book = made('line')
  change(book, 'setStyle', { range: 'Sheet1!B2:B4', numberFormat: '0%' })
  change(book, 'setStyle', { range: 'Sheet1!B3', numberFormat: '0.00%' })
  const line = (): unknown => {
    const { plot } = chart(book).spec
    return plot.kind === 'axes'
      ? [plot.groups[0].series[0].values.format, plot.groups[0].series[0].values.formats]
      : undefined
  }
  expect(line()).toEqual(['0%', [[1, '0.00%']]])
  change(book, 'setStyle', { range: 'Sheet1!B2:B4', numberFormat: 'General' })
  expect(line()).toEqual(['General', undefined])
})
it('H07 refuses a format of its own for numbers that come from cells', () => {
  const book = made('column')
  expect(
    change(book, 'addSeries', {
      chart: 'Sheet1!Share',
      data: { series: [{ name: 'More', values: 'Sheet1!C2:C4', format: '0%' }] },
    }),
  ).toContain('set the number format of the cells')
})
