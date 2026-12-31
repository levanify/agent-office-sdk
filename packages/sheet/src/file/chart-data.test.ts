import { describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { openChart, shelfContext, type Chart } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { chartsRead } from '../changing/book-charts.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { emptyWorkbook, sheet as sheetType } from '../public.ts'
import { startCalculating } from '../calculator/start-calculating.ts'
import { settleWorkbook } from '../calculator/settle.ts'
import { faultsIn, formulaAt, opened, partIn, pathsIn, put, reopened, sameFile, valueAt, written } from './made-file.ts'
import { readPackage, readWorkbook } from './read-workbook.ts'

const context = shelfContext(),
  at = '2026-12-19T00:00:00Z'
function change(book: Workbook, edit: string, input: unknown): void {
  const ready = sheetType.listed(edit)?.prepare(book, input, context),
    done = ready === undefined || isRefusal(ready) ? ready : ready.run(book)
  if (done === undefined || isRefusal(done)) throw new Error(`${edit}: ${done?.message ?? 'not known'}`)
  if (book.calculator !== undefined) settleWorkbook(book, { now: at, fresh: 'no' })
}
const charts = (book: WorkbookReader): readonly Chart[] => {
  const { charts: read } = chartsRead(book)
  return book.sheets
    .flatMap((s) => s.parts.drawings)
    .flatMap((d) => {
      const files = read.files(d.id),
        found = files === undefined ? undefined : openChart(files)
      return found?.kind === 'editable' ? [found.chart] : []
    })
}
const tidy = (v: unknown): unknown =>
  v === null || v === '' || v === '#N/A' ? 0 : typeof v === 'number' ? Number(v.toPrecision(12)) : v
const shown = ({ spec: { plot } }: Chart): unknown =>
  plot.kind === 'axes'
    ? plot.groups
        .flatMap((g) => g.series)
        .map((s) => ({
          values: s.values.values.map(tidy),
          texts: s.labels?.cells?.texts.map((t) => (t === '0' ? 0 : tidy(t))),
        }))
    : plot.kind
const drawn = (book: WorkbookReader): readonly unknown[] => charts(book).map(shown)
const kinds = (book: WorkbookReader): readonly unknown[] => charts(book).map(({ spec }) => spec.finance?.kind)

const table: readonly (readonly unknown[])[] = [
  ['Step', 'Change', 'Low', 'Middle', 'High', 'North', 'South', 'Sales'],
  ['Start', 100, 8, 9, 12, 20, 30, 100],
  ['New', 35, 9, 10, 14, 25, '', 120],
  ['Lost', -222, 7, 9, 11, 30, 35, 90],
  ['Prices', 18, 10, 12, 16, 35, 40, 160],
  ['End', '', 9, 11, 13, 40, 45, 200],
]
const labels = 'Sheet1!A2:A6',
  one = (column: string, name = column): unknown => ({ name, values: `Sheet1!${column}2:${column}6` })
function fourCharts(rows = table): Workbook {
  const book = emptyWorkbook('Plan')
  startCalculating(book)
  change(book, 'setCells', { at: 'Sheet1!A1', values: rows })
  change(book, 'addChart', {
    on: 'Sheet1!K2',
    kind: 'bridge',
    name: 'Bridge',
    data: { labels, series: [one('B')] },
    totals: ['End'],
  })
  change(book, 'addChart', {
    on: 'Sheet1!K20',
    kind: 'football_field',
    name: 'Field',
    data: { labels, series: [one('C'), one('D'), one('E')] },
  })
  change(book, 'addChart', {
    on: 'Sheet1!K40',
    kind: 'stacked_with_totals',
    name: 'Totals',
    data: { labels, series: [one('F'), one('G')] },
  })
  change(book, 'addChart', {
    on: 'Sheet1!K60',
    kind: 'growth_line',
    name: 'Growth',
    data: { labels, series: [one('H')] },
  })
  change(book, 'addChart', { on: 'Sheet1!K80', kind: 'column', name: 'Average', data: { labels, series: [one('H')] } })
  change(book, 'addSeries', { chart: 'Sheet1!Average', straight: { averageOf: 'H' } })
  return book
}
const raw = (bytes: Uint8Array): Workbook => readPackage(OfficePackage.open(bytes), { title: 'Plan', zone: 'UTC' }).book
function changedOutside(bytes: Uint8Array, work: (book: Workbook) => void): Uint8Array {
  const book = raw(bytes)
  startCalculating(book)
  work(book)
  settleWorkbook(book, { now: at, fresh: 'no' })
  return written(book).bytes
}
const chartParts = (bytes: Uint8Array): readonly string[] =>
  pathsIn(bytes)
    .filter((p) => /charts\/chart\d+\.xml$/.test(p))
    .map((p) => partIn(bytes, p))

describe('charts whose bars are worked out', () => {
  it('H02 H09 leaves as formulas on a hidden sheet, with no fixed number in the chart', () => {
    const bytes = written(fourCharts()).bytes,
      outside = raw(bytes),
      [, helper] = outside.sheets
    expect(faultsIn(bytes)).toEqual([])
    expect([helper?.name, helper?.visibility, outside.sheets.length]).toEqual(['Chart data', 'hidden', 2])
    for (const text of chartParts(bytes)) expect(text).not.toMatch(/<c:numLit>|<c:strLit>/)
    expect(
      helper === undefined
        ? 0
        : [...helper.filledRows.values()]
            .flatMap((r) => [...r.values()])
            .filter((c) => c.formula !== undefined && c.result === undefined).length,
    ).toBe(0)
    expect(valueAt(outside, "'Chart data'!F7")).toBe(100)
  })
  it('S18 keeps the lock of the workbook when it writes the sheet for its charts [cap:SH-70]', () => {
    const book = fourCharts()
    change(book, 'protectWorkbook', { on: true, allowed: [] })
    expect(partIn(written(book).bytes, 'xl/workbook.xml')).toContain('lockStructure="1"')
  })
  it('H09 comes back as the same charts, and an unchanged file stays the same file', () => {
    const book = fourCharts(),
      bytes = written(book).bytes,
      { book: again, notes } = readWorkbook(bytes, { title: 'Plan', zone: 'UTC' })
    expect([again.sheets.map((s) => s.name), notes, kinds(again)]).toEqual([
      ['Sheet1'],
      [],
      ['bridge', 'football_field', 'stacked_totals', 'growth', undefined],
    ])
    expect(again.sheets[0]?.parts.drawings.map((d) => d.chart)).toEqual(
      book.sheets[0]?.parts.drawings.map((d) => d.chart),
    )
    expect(sameFile(written(again).bytes, bytes)).toBe(true)
    put(again, 'Z9', { typed: 5 })
    const later = written(again).bytes
    expect([partIn(later, 'xl/worksheets/sheet2.xml'), chartParts(later)]).toEqual([
      partIn(bytes, 'xl/worksheets/sheet2.xml'),
      chartParts(bytes),
    ])
  })
  it('H02 follows a cell that is changed outside, as if it had been changed here', () => {
    const bytes = written(fourCharts()).bytes,
      changes: readonly (readonly [string, number])[] = [
        ['B2', -40],
        ['B5', 300],
        ['C3', 3],
        ['E5', 60],
        ['G3', 12],
        ['H6', 50],
      ]
    const outside = changedOutside(bytes, (book) => {
        for (const [cell, n] of changes) put(book, cell, { typed: n })
      }),
      here = fourCharts()
    for (const [cell, n] of changes) change(here, 'setCells', { at: `Sheet1!${cell}`, values: [[n]] })
    expect(drawn(raw(outside))).toEqual(drawn(here))
    expect(drawn(opened(outside))).toEqual(drawn(here))
  })
  it('H03 H16 keeps its places when rows are inserted and the sheet is renamed outside', () => {
    const bytes = written(fourCharts()).bytes,
      work = (book: Workbook): void => {
        change(book, 'insertRows', { before: 'Sheet1!4', count: 1 })
        change(book, 'insertColumns', { before: 'Sheet1!A', count: 1 })
        change(book, 'renameSheet', { sheet: 'Sheet1', name: "Bob's plan" })
      }
    const back = opened(changedOutside(bytes, work)),
      here = fourCharts()
    work(here)
    expect([back.sheets.map((s) => s.name), kinds(back)]).toEqual([["Bob's plan"], kinds(here)])
    expect(drawn(back)).toEqual(drawn(here))
    change(back, 'setCells', { at: "'Bob''s plan'!C5", values: [[12]] })
    change(here, 'setCells', { at: "'Bob''s plan'!C5", values: [[12]] })
    expect(drawn(back)).toEqual(drawn(here))
  })
  it('H03 does not draw old bars when numbers were added to its rows outside, and takes them in here', () => {
    const outside = changedOutside(written(fourCharts()).bytes, (book) => {
      change(book, 'insertRows', { before: 'Sheet1!4', count: 1 })
      change(book, 'setCells', { at: 'Sheet1!A4', values: [['More', 50, 8, 9, 10, 1, 2, 3]] })
    })
    expect(valueAt(raw(outside), "'Chart data'!B7")).toBe('This chart leaves out rows that were added to its data')
    expect(valueAt(raw(outside), "'Chart data'!F7")).toEqual({ error: '#N/A' })
    const back = opened(outside),
      here = fourCharts()
    change(here, 'insertRows', { before: 'Sheet1!4', count: 1 })
    change(here, 'setCells', { at: 'Sheet1!A4', values: [['More', 50, 8, 9, 10, 1, 2, 3]] })
    expect(drawn(back)).toEqual(drawn(here))
  })
  it('H03 stays as it was when an empty row comes between its rows outside, or a number after the last one', () => {
    const bytes = written(fourCharts()).bytes,
      between = changedOutside(bytes, (book) => {
        change(book, 'insertRows', { before: 'Sheet1!4', count: 1 })
      }),
      after = changedOutside(bytes, (book) => {
        change(book, 'setCells', { at: 'Sheet1!A7', values: [['More', 50, 8, 9, 10, 1, 2, 3]] })
      })
    expect(drawn(raw(between)).slice(0, 4)).toEqual(drawn(raw(bytes)).slice(0, 4))
    expect(drawn(raw(after))).toEqual(drawn(raw(bytes)))
  })
  it('H03 keeps the other bars when a row was deleted outside', () => {
    const work = (book: Workbook): void => {
        change(book, 'deleteRows', { rows: ['Sheet1!3:3'] })
      },
      back = opened(changedOutside(written(fourCharts()).bytes, work)),
      here = fourCharts()
    work(here)
    expect(drawn(back)).toEqual(drawn(here))
  })
  it.each([
    ['a number typed over a formula', "'Chart data'!H9", 5],
    ['a word beside it', "'Chart data'!AA3", 'mine'],
  ] as const)('H08 stays an ordinary sheet and ordinary charts after %s outside', (_, cell, typed) => {
    const { book, notes } = readWorkbook(
      changedOutside(written(fourCharts()).bytes, (outside) => {
        put(outside, cell, { typed, formula: undefined, result: undefined })
      }),
      { title: 'Plan', zone: 'UTC' },
    )
    expect([book.sheets.map((s) => s.name), kinds(book)]).toEqual([
      ['Sheet1', 'Chart data'],
      [undefined, undefined, undefined, undefined, undefined],
    ])
    expect(notes.join()).toContain('Bridge, Field, Totals, Growth, Average')
    expect(reopened(book).sheets.map((s) => s.name)).toEqual(['Sheet1', 'Chart data'])
  })
  it('H08 stays when another formula reads the sheet', () => {
    const { book } = readWorkbook(
      changedOutside(written(fourCharts()).bytes, (outside) => {
        change(outside, 'setCells', { at: 'Sheet1!J1', values: [["='Chart data'!F9"]] })
      }),
      { title: 'Plan', zone: 'UTC' },
    )
    expect([book.sheets.length, formulaAt(book, 'J1')]).toEqual([2, "'Chart data'!F9"])
  })
  it('H02 gives fixed numbers in the copy with numbers only, and formulas in the clean copy', () => {
    const numbers = written(fourCharts(), 'numbers').bytes,
      clean = written(fourCharts(), 'clean').bytes
    expect([raw(numbers).sheets.length, chartParts(numbers).some((t) => t.includes('<c:numLit>'))]).toEqual([1, true])
    expect([
      raw(clean).sheets.length,
      chartParts(clean).some((t) => t.includes('<c:numLit>')),
      faultsIn(clean),
    ]).toEqual([2, false, []])
    expect(drawn(opened(clean))).toEqual(drawn(fourCharts()))
  })
  it('H09 goes when its charts go, and makes room for a sheet with its name', () => {
    const again = reopened(fourCharts())
    for (const name of ['Bridge', 'Field', 'Totals', 'Growth', 'Average'])
      change(again, 'deleteShapes', { shapes: [`Sheet1!${name}`] })
    expect(raw(written(again).bytes).sheets.map((s) => s.name)).toEqual(['Sheet1'])
    const taken = fourCharts()
    change(taken, 'addSheet', { name: 'Chart data' })
    expect(raw(written(taken).bytes).sheets.map((s) => s.name)).toEqual(['Sheet1', 'Chart data', 'Chart data 2'])
    expect(reopened(taken).sheets.map((s) => s.name)).toEqual(['Sheet1', 'Chart data'])
  })
  it('H02 leaves hidden rows out, breaks at an error and says which range is not in order', () => {
    const book = fourCharts()
    change(book, 'setCells', { at: 'Sheet1!B3', values: [['=1/0']] })
    change(book, 'setHidden', { rows: ['Sheet1!5:5'], hidden: true })
    const bytes = written(book).bytes,
      back = opened(bytes)
    expect(drawn(raw(bytes))).toEqual(drawn(book))
    expect([back.sheets.length, drawn(back)]).toEqual([1, drawn(book)])
    const wrong = raw(
        changedOutside(written(fourCharts()).bytes, (outside) => {
          put(outside, 'C4', { typed: 99 })
        }),
      ),
      found = [...(wrong.sheets[1]?.filledRows.values() ?? [])]
        .flatMap((r) => [...r.values()])
        .map((c) => (c.result !== undefined && 'value' in c.result ? c.result.value : null))
    expect(found).toContain('Low, middle and high are not in order: Lost')
  })
  it('H02 H07 joins two levels of labels into one, and reads them back as two', () => {
    const book = emptyWorkbook('Plan')
    startCalculating(book)
    change(book, 'setCells', {
      at: 'Sheet1!A1',
      values: [
        ['Year', 'Half', 'Change'],
        ['FY25', 'H1', 10],
        ['', 'H2', 5],
        ['FY26', 'H1', -20],
        ['', 'H2', -5],
      ],
    })
    change(book, 'addChart', { on: 'Sheet1!F2', kind: 'bridge', data: { range: 'Sheet1!A1:C5' }, totals: [] })
    const bytes = written(book).bytes
    expect(drawn(opened(bytes))).toEqual(drawn(book))
    expect(partIn(bytes, 'xl/worksheets/sheet2.xml')).toContain('TRIM(')
    expect(opened(bytes).sheets[0]?.parts.drawings.map((d) => d.chart)).toEqual(
      book.sheets[0]?.parts.drawings.map((d) => d.chart),
    )
  })
})
