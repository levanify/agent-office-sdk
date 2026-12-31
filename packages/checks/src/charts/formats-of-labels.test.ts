import { Schema } from 'effect'
import { Address, ArtifactId, isRefusal, type Context } from '@office/core'
import { deck as deckType, emptyDeck, readDeck, writeDeck } from '@office/deck'
import { chartsRead as chartsInText, doc as docType, emptyDocument, readDocument, writeDocument } from '@office/doc'
import {
  chartSays,
  drawChart,
  loadFonts,
  openChart,
  plainTheme,
  shelfContext,
  type Chart,
  type FontBook,
  type HasCharts,
  type Instruction,
} from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import {
  chartsWritten,
  emptyWorkbook,
  readWorkbook,
  sheet as sheetType,
  valueAt,
  writeWorkbook,
  type Workbook,
} from '@office/sheet'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'

const artifact = 'a_model',
  actual = '0"A"',
  estimate = '0"E"',
  years = [2024, 2025, 2026, 2027],
  shownYears = ['2024A', '2025A', '2026E', '2027E']
type Run = (name: string, input: object) => void
interface Type<File> {
  readonly listed: (name: string) =>
    | {
        readonly prepare: (
          file: File,
          input: unknown,
          context: Context,
        ) => { readonly run: (file: File) => unknown } | { readonly refused: string; readonly message: string }
      }
    | undefined
}
const runIn =
  <File>(type: Type<File>, file: File, context: Context): Run =>
  (name, input) => {
    const ready = type.listed(name)?.prepare(file, input, context)
    if (ready === undefined || 'refused' in ready) throw new Error(`${name}: ${ready?.message ?? 'is not there'}`)
    ready.run(file)
  }
function model(): { readonly book: Workbook; readonly run: Run; readonly linked: Context['linked'] } {
  const book = emptyWorkbook('Model'),
    run = runIn(sheetType, book, shelfContext())
  run('setCells', {
    at: 'Sheet1!A1',
    values: [
      ['Year', ...years],
      ['Revenue', 296, 318.4, 341, 363],
      ['Margin', 0.125, 0.131, 14.2, 14.9],
    ],
  })
  run('setStyle', { range: 'Sheet1!B1:C1', numberFormat: actual })
  run('setStyle', { range: 'Sheet1!D1:E1', numberFormat: estimate })
  run('setStyle', { range: 'Sheet1!B2:E2', numberFormat: '0.0' })
  run('setStyle', { range: 'Sheet1!B3:C3', numberFormat: '0.0%' })
  run('setStyle', { range: 'Sheet1!D3:E3', numberFormat: '0.0"x"' })
  const linked: Context['linked'] = (id, address) => {
    const value = id === artifact ? valueAt(book, address) : undefined
    return value === undefined
      ? undefined
      : {
          ...value,
          artifact: Schema.decodeUnknownSync(ArtifactId)(id),
          address: Schema.decodeUnknownSync(Address)(address),
          revision: 1,
        }
  }
  return { book, run, linked }
}
interface Opened {
  readonly run: Run
  readonly charts: () => HasCharts['charts']
  readonly again: () => HasCharts['charts']
  readonly bytes: () => Uint8Array
}
function inDeck(context: Context): Opened {
  const file = emptyDeck('Charts'),
    run = runIn(deckType, file, context),
    bytes = (): Uint8Array => writeDeck(file).bytes
  run('addSlide', { layout: 'Title Only', where: 'end', title: 'Revenue' })
  return { run, bytes, charts: () => file.charts, again: () => readDeck(bytes(), 'Charts').deck.charts }
}
function inDocument(context: Context): Opened {
  const file = emptyDocument('Charts'),
    run = runIn(docType, file, context),
    bytes = (): Uint8Array => writeDocument(file).bytes
  return {
    run,
    bytes,
    charts: () => chartsInText(file).charts,
    again: () => chartsInText(readDocument(bytes(), 'Charts').doc).charts,
  }
}
const savedBook = (book: Workbook): Uint8Array => writeWorkbook(book, { copy: 'full', now: shelfContext().now }).bytes
const readBook = (bytes: Uint8Array): HasCharts['charts'] =>
  chartsWritten(readWorkbook(bytes, { title: 'Model', zone: 'UTC' }).book).charts
function inBook(context: Context): Opened {
  const file = emptyWorkbook('Charts'),
    run = runIn(sheetType, file, context),
    bytes = (): Uint8Array => savedBook(file)
  return { run, bytes, charts: () => chartsWritten(file).charts, again: () => readBook(bytes()) }
}
const chartIn = (charts: HasCharts['charts'], name: string): Chart => {
  const at = charts.find(name),
    files = isRefusal(at) ? undefined : charts.files(at),
    found = files === undefined ? undefined : openChart(files)
  if (found?.kind !== 'editable') throw new Error(`There is no chart ${name}`)
  return found.chart
}
const textsOf = (all: readonly Instruction[]): readonly string[] =>
  all.flatMap((i) => (i.kind === 'glyphs' ? [i.text] : 'inside' in i ? textsOf(i.inside) : []))
let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
})
const drawn = (chart: Chart): readonly string[] =>
  textsOf(drawChart(chart, { x: 0, y: 0, width: 600, height: 300 }, fonts, plainTheme()).instructions)
const first = (chart: Chart): readonly (string | undefined)[] => chartSays(chart).rows.map((r) => r[0])
const xmlOf = (bytes: Uint8Array): string => {
  const pack = OfficePackage.open(bytes)
  return pack.paths
    .filter((p) => /charts\/chart[^/]*\.xml$/.test(p))
    .map((p) => pack.text(p) ?? '')
    .join('')
}

const files = [
  { type: 'a deck', open: inDeck, place: { on: 'Slide 1', name: 'Years' }, name: 'Slide 1/Years' },
  { type: 'a document', open: inDocument, place: { where: 'end', name: 'Years' }, name: 'chart 1' },
  { type: 'a spreadsheet', open: inBook, place: { on: 'Sheet1!F2', name: 'Years' }, name: 'Sheet1!Years' },
] as const
const shapes = [
  { how: 'a table', data: { artifact, range: 'Sheet1!A1:E2' } },
  {
    how: 'ranges',
    data: { artifact, labels: 'Sheet1!B1:E1', series: [{ name: '=Sheet1!A2', values: 'Sheet1!B2:E2' }] },
  },
]
describe.each(files.flatMap((f) => shapes.map((s) => ({ ...f, ...s }))))(
  'actual and estimated years in $type, from $how',
  ({ open, place, name, data }) => {
    const made = (kind = 'column'): { readonly source: ReturnType<typeof model>; readonly file: Opened } => {
      const source = model(),
        file = open(shelfContext(source.linked))
      file.run('addChart', { ...place, kind, data })
      return { source, file }
    }
    it('H07 shows each year in the format of its own cell, in words, in the picture, and in the file', () => {
      const { file } = made()
      for (const charts of [file.charts(), file.again()]) {
        expect(first(chartIn(charts, name))).toEqual(shownYears)
        expect(drawn(chartIn(charts, name))).toEqual(expect.arrayContaining(shownYears))
      }
      expect(xmlOf(file.bytes())).toMatch(/<c:pt idx="2" formatCode="0&quot;E&quot;"><c:v>2026<\/c:v>/)
    })
    it('H07 shows them in the legend and beside the slices of a pie', () => {
      const { file } = made('pie')
      file.run('setChartText', { chart: name, labels: { shows: ['category'] }, legend: 'right' })
      const words = drawn(chartIn(file.again(), name))
      for (const year of shownYears) expect(words.filter((w) => w === year)).toHaveLength(2)
    })
    it('H03 H07 takes a new format over when nothing but the format of the source changed', () => {
      const { source, file } = made()
      source.run('setStyle', { range: 'Sheet1!D1', numberFormat: actual })
      source.run('setStyle', { range: 'Sheet1!E1', numberFormat: 'General' })
      file.run('updateLinks', { links: 'all' })
      for (const charts of [file.charts(), file.again()])
        expect(first(chartIn(charts, name))).toEqual(['2024A', '2025A', '2026A', '2027'])
      source.run('setStyle', { range: 'Sheet1!B1:E1', numberFormat: 'General' })
      file.run('updateLinks', { links: 'all' })
      expect(drawn(chartIn(file.again(), name))).toEqual(expect.arrayContaining(['2024', '2025', '2026', '2027']))
    })
    it('H03 H07 never calls a typed year an actual one because its neighbours are', () => {
      const { file } = made()
      file.run('setChartData', {
        chart: name,
        data: { labels: [2025, 2026, 2027, 2028], series: [{ name: 'Revenue', values: [1, 2, 3, 4] }] },
      })
      expect(first(chartIn(file.again(), name))).toEqual(['2025A', '2026E', '2027E', '2028'])
    })
  },
)
describe.each(files)('the numbers on the bars in $type', ({ open, place, name }) => {
  const data = { artifact, labels: 'Sheet1!B1:E1', series: [{ name: 'Margin', values: 'Sheet1!B3:E3' }] }
  it('H07 says each number as its own cell does, also after an update', () => {
    const source = model(),
      file = open(shelfContext(source.linked))
    file.run('addChart', { ...place, kind: 'column', data })
    file.run('setChartText', { chart: name, labels: { shows: ['value'] } })
    expect(drawn(chartIn(file.again(), name))).toEqual(expect.arrayContaining(['12.5%', '13.1%', '14.2x', '14.9x']))
    source.run('setStyle', { range: 'Sheet1!C3', numberFormat: '0%' })
    file.run('updateLinks', { links: 'all' })
    expect(drawn(chartIn(file.again(), name))).toEqual(expect.arrayContaining(['12.5%', '13%', '14.2x', '14.9x']))
  })
  it('H03 H07 keeps the format that somebody asked for', () => {
    const source = model(),
      file = open(shelfContext(source.linked))
    file.run('addChart', {
      ...place,
      kind: 'column',
      data: {
        artifact,
        labels: 'Sheet1!B1:E1',
        labelFormat: '0',
        series: [{ name: 'Revenue', values: 'Sheet1!B2:E2', format: '#,##0.00' }],
      },
    })
    source.run('setCells', { at: 'Sheet1!E2', values: [[1400]] })
    file.run('updateLinks', { links: 'all' })
    expect(chartSays(chartIn(file.again(), name)).rows).toEqual([
      ['2024', '296.00'],
      ['2025', '318.40'],
      ['2026', '341.00'],
      ['2027', '1,400.00'],
    ])
  })
})
describe('actual and estimated years on a sheet', () => {
  const again = (book: Workbook): HasCharts['charts'] => readBook(savedBook(book))
  it.each(['column', 'stacked_with_totals', 'growth_line', 'bridge', 'football_field'])(
    'H07 shows each year in the format of its own cell: %s',
    (kind) => {
      const { book, run } = model(),
        name = 'Sheet1!Chart 1'
      run('addChart', {
        on: 'Sheet1!H2',
        kind,
        data: {
          labels: 'Sheet1!B1:E1',
          series: [
            { name: 'One', values: 'Sheet1!B3:E3' },
            ...(kind === 'football_field' ? [{ name: 'Two', values: 'Sheet1!B2:E2' }] : []),
          ],
        },
        ...(kind === 'bridge' ? { totals: [1, 4] } : {}),
      })
      for (const charts of [chartsWritten(book).charts, again(book)]) {
        expect(first(chartIn(charts, name))).toEqual(shownYears)
        expect(drawn(chartIn(charts, name))).toEqual(expect.arrayContaining(shownYears))
      }
      run('setStyle', { range: 'Sheet1!D1', numberFormat: actual })
      for (const charts of [chartsWritten(book).charts, again(book)])
        expect(first(chartIn(charts, name))).toEqual(['2024A', '2025A', '2026A', '2027E'])
    },
  )
  it('H07 says the steps of a bridge and the totals of a stack as their cells do', () => {
    const { book, run } = model(),
      series = [{ name: 'One', values: 'Sheet1!B3:E3' }],
      labels = 'Sheet1!B1:E1'
    run('addChart', { on: 'Sheet1!H2', kind: 'bridge', data: { labels, series }, totals: [1] })
    run('addChart', { on: 'Sheet1!H22', kind: 'stacked_with_totals', data: { labels, series } })
    for (const charts of [chartsWritten(book).charts, again(book)])
      for (const name of ['Sheet1!Chart 1', 'Sheet1!Chart 2'])
        expect(drawn(chartIn(charts, name))).toEqual(expect.arrayContaining(['12.5%', '13.1%', '14.2x', '14.9x']))
  })
  it('H02 H07 writes the marks of the years above the quarters into the file of a finance chart', () => {
    const book = emptyWorkbook('Model'),
      run = runIn(sheetType, book, shelfContext())
    run('setCells', {
      at: 'Sheet1!A1',
      values: [
        ['', '', 'Step'],
        [2025, 'Q4', 10],
        [2026, 'Q1', 5],
        ['', 'Q2', 7],
      ],
    })
    run('setStyle', { range: 'Sheet1!A2', numberFormat: actual })
    run('setStyle', { range: 'Sheet1!A3', numberFormat: estimate })
    run('addChart', { on: 'Sheet1!H2', kind: 'bridge', data: { range: 'Sheet1!A1:C4' }, totals: [1] })
    const pack = OfficePackage.open(savedBook(book))
    expect(
      pack.paths
        .filter((p) => p.startsWith('xl/worksheets/'))
        .map((p) => pack.text(p) ?? '')
        .join(''),
    ).toContain('2026E Q1')
    expect(first(chartIn(again(book), 'Sheet1!Chart 1'))).toEqual(
      first(chartIn(chartsWritten(book).charts, 'Sheet1!Chart 1')),
    )
  })
})
