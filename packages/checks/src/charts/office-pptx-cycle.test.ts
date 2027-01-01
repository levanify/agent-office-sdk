import { Schema } from 'effect'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { isAbsolute, join } from 'node:path'
import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import {
  chartGraphicNames,
  ChartInput,
  chartKinds,
  chartSays,
  loadFonts,
  openToDraw,
  shelfContext,
  workbookPointerOf,
  type ChartKind,
  type FontBook,
} from '@office/draw'
import { firstNumbersOf } from '@office/draw/editor'
import { OfficePackage, attribute, checkPackage, child, everyElement, textOf, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'

const expectedFamily: Readonly<Record<ChartKind, string>> = {
  column: 'column',
  stacked_column: 'stacked column',
  percent_column: '100% stacked column',
  bar: 'bar',
  stacked_bar: 'stacked bar',
  percent_bar: '100% stacked bar',
  line: 'line',
  area: 'area',
  stacked_area: 'stacked area',
  percent_area: '100% area',
  pie: 'pie',
  doughnut: 'doughnut',
  scatter: 'scatter',
  bubble: 'bubble',
  radar: 'radar',
  filled_radar: 'filled radar',
  combo: 'column and line',
  bridge: 'bridge',
  football_field: 'football field',
  stacked_with_totals: 'stacked totals',
  growth_line: 'growth',
  gauge: 'gauge',
  candlestick: 'candlestick',
  high_low_close: 'high low close',
  funnel: 'funnel',
  treemap: 'treemap',
  sunburst: 'sunburst',
}

function success<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function required<T>(item: T | undefined, what: string): T {
  if (item === undefined) throw new Error('Missing ' + what)
  return item
}

function checkNumbers(chart: Element, book: OfficePackage, kind: ChartKind) {
  const sheet = required(book.xml('xl/worksheets/sheet1.xml'), 'embedded worksheet')
  const cells = new Map<string, string>()
  for (const cell of everyElement(sheet)) {
    if (cell.name === 'c') cells.set(required(attribute(cell, 'r'), 'cell address'), textOf(child(cell, 'v')))
  }
  const ranges: string[] = []
  let values = 0
  for (const ref of everyElement(chart)) {
    if (ref.name !== 'c:numRef' && ref.name !== 'cx:numDim') continue
    const formula = textOf(child(ref, 'c:f') ?? child(ref, 'cx:f'))
    const address = required(
      /^Sheet1!\$([A-Z]+)\$(\d+):\$\1\$(\d+)$/.exec(formula) ?? undefined,
      'numeric range ' + formula,
    )
    const col = required(address[1], 'column')
    const start = Number(address[2])
    const count = Number(address[3]) - start + 1
    const cache = required(child(ref, 'c:numCache') ?? child(ref, 'cx:lvl'), formula)
    const size = attribute(child(cache, 'c:ptCount'), 'val') ?? attribute(cache, 'ptCount')
    expect(Number(size), kind + ' ' + formula).toBe(count)
    expect(count, formula).toBeGreaterThan(0)
    const points = new Map<number, string>()
    for (const point of everyElement(cache)) {
      if (point.name !== 'c:pt' && point.name !== 'cx:pt') continue
      const index = Number(attribute(point, 'idx'))
      expect(Number.isInteger(index) && index >= 0 && index < count && !points.has(index), formula).toBe(true)
      points.set(index, textOf(point))
    }
    for (let i = 0; i < count; i++) {
      const cell = col + String(start + i)
      expect(points.get(i), kind + ' ' + cell).toBe(cells.get(cell))
    }
    values += points.size
    ranges.push(formula)
  }
  expect(values, kind).toBeGreaterThan(0)
  return ranges
}

function inspect(bytes: Uint8Array, kind: ChartKind) {
  const pack = OfficePackage.open(bytes)
  expect(checkPackage(pack), kind).toEqual([])
  const slide = required(
    pack.paths.find((p) => /^ppt\/slides\/[^/]+\.xml$/.test(p)),
    'slide',
  )
  const body = required(pack.xml(slide), slide)
  const chart = required(
    [...everyElement(body)].find((e) => chartGraphicNames.has(e.name)),
    'chart graphic',
  )
  const chartPart = required(
    pack.relations(slide).find((r) => r.id === attribute(chart, 'r:id')),
    'chart relationship',
  )
  expect(chartPart.external).toBe(false)
  expect(chartPart.type).toMatch(/\/chart(Ex)?$/)
  const xml = required(pack.xml(chartPart.target), chartPart.target)
  const workbook = required(
    pack.relations(chartPart.target).find((r) => r.id === workbookPointerOf(xml)),
    'workbook relationship',
  )
  expect(workbook.external).toBe(false)
  expect(workbook.type).toMatch(/\/package$/)
  const data = required(pack.bytes(workbook.target), workbook.target)
  const book = OfficePackage.open(data)
  expect(checkPackage(book), kind).toEqual([])
  const ranges = checkNumbers(xml, book, kind)
  const { opened } = openToDraw(xml)
  if (opened.kind === 'kept') throw new Error(kind + ' ' + opened.why)
  const report = chartSays(opened.chart)
  expect(report.kind, kind).toBe(expectedFamily[kind])
  return { report, data, ranges }
}

function checkRows(kind: ChartKind, rows: readonly (readonly string[])[]) {
  const input = firstNumbersOf(kind)
  if ('points' in input) {
    const [points] = input.points
    const expected = points.x.map((x, i) => [x, points.y[i], ...('size' in points ? [points.size[i]] : [])].map(String))
    expect(
      rows.map((row) => row.slice(2)),
      kind,
    ).toEqual(expected)
  } else {
    const expected = input.labels.map((_, i) => input.series.map((s) => String(s.values[i])))
    expect(
      rows.map((row) => row.slice(1, input.series.length + 1)),
      kind,
    ).toEqual(expected)
  }
}

function createSlide(kind: ChartKind) {
  const deck = decks.create('Example', { context: shelfContext })
  try {
    success(
      deck.edit([
        { edit: 'addSlide', layout: 'Title Only', where: 'end' },
        {
          edit: 'addChart',
          name: 'Exhibit',
          on: 'Slide 1',
          kind,
          data: Schema.decodeUnknownSync(ChartInput.fields.data)(firstNumbersOf(kind)),
        },
      ]),
    )
    return success(deck.exportOffice()).bytes
  } finally {
    deck.dispose()
  }
}

function revise(bytes: Uint8Array, name: string, title: string) {
  const copy = success(decks.importOffice(bytes, name, { context: shelfContext }))
  try {
    success(copy.edit([{ edit: 'setChartText', chart: 'Slide 1/Exhibit', title }]))
    return success(copy.exportOffice()).bytes
  } finally {
    copy.dispose()
  }
}

function checkTitle(bytes: Uint8Array, name: string, title: string, fonts: FontBook) {
  const reopened = success(decks.importOffice(bytes, name, { context: shelfContext }))
  try {
    const pages = success(reopened.pages(fonts))
    expect(pages.count, name).toBe(1)
    const page = required(pages.page(0), name)
    expect(
      seenIn(page.instructions).texts.map((t) => t.text),
      name,
    ).toContain(title)
  } finally {
    reopened.dispose()
  }
}

it('H07 H09 preserves all 27 PPTX chart families and their embedded data after a title edit [cap:CMD-DECK-SET-CHART-TEXT]', async () => {
  const output = process.env['OFFICE_OOXML_OUTPUT']
  if (output !== undefined) {
    if (!isAbsolute(output)) throw new Error('OFFICE_OOXML_OUTPUT must be a new absolute directory')
    await mkdir(output)
  }
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  expect(chartKinds).toHaveLength(27)
  for (const kind of chartKinds) {
    const name = kind + '.pptx'
    const created = createSlide(kind)
    const before = inspect(created, kind)
    expect(before.report.title, kind).toBe('')
    checkRows(kind, before.report.rows)
    const title = 'Revised'
    const edited = revise(created, name, title)
    const after = inspect(edited, kind)
    expect(after.report, kind).toEqual({ ...before.report, title })
    expect(after.ranges, kind).toEqual(before.ranges)
    expect(Buffer.from(after.data).equals(before.data), kind).toBe(true)
    checkTitle(edited, name, title, fonts)
    if (output !== undefined) {
      await writeFile(join(output, kind + '-created.pptx'), created, { flag: 'wx' })
      await writeFile(join(output, kind + '-edited.pptx'), edited, { flag: 'wx' })
    }
  }
})
