import { Schema } from 'effect'
import { Address, ArtifactId, isRefusal, type Context, type Refusal } from '@office/core'
import { deck as deckType, emptyDeck } from '@office/deck'
import { chartsRead as chartsInText, doc as docType, emptyDocument } from '@office/doc'
import { chartSays, openChart, shelfContext, type ChartSays, type HasCharts, type Link } from '@office/draw'
import { chartsRead, emptyWorkbook, sheet as sheetType, valueAt } from '@office/sheet'
import { describe, expect, it } from 'vitest'
import { putBack } from './put-back.ts'

const artifact = 'a_model',
  years = ['2023', '2024', '2025']
interface Shown {
  readonly ask: (name: string, input: object) => Refusal | (() => void)
  readonly run: (name: string, input: object) => () => void
  readonly says: (chart: string) => ChartSays
  readonly links: () => readonly Link[]
}
function source() {
  const book = emptyWorkbook('Model'),
    run = (name: string, input: object): void => {
      const ready = sheetType.listed(name)?.prepare(book, input, shelfContext())
      if (ready === undefined || isRefusal(ready)) throw new Error(ready?.message ?? name)
      ready.run(book)
    }
  run('setCells', {
    at: 'Sheet1!A1',
    values: [
      ['Year', 'Cloud', 'Devices', 'Step'],
      ...years.map((y, i) => [`FY${y}`, 10 * (i + 1), 5 + i, i === 1 ? -4 : 20]),
    ],
  })
  const reading = { gone: false }
  const linked: Context['linked'] = (id, address) => {
    const value = id !== artifact || reading.gone ? undefined : valueAt(book, address)
    return value === undefined
      ? undefined
      : {
          ...value,
          artifact: Schema.decodeUnknownSync(ArtifactId)(id),
          address: Schema.decodeUnknownSync(Address)(address),
          revision: 1,
        }
  }
  return {
    run,
    set: (at: string, value: string | number | null) => {
      run('setCells', { at: `Sheet1!${at}`, values: [[value]] })
    },
    linked,
    reading,
  }
}
function shown(file: HasCharts, perform: (name: string, input: object) => Refusal | (() => void)): Shown {
  const run = (name: string, input: object): (() => void) => {
    const done = perform(name, input)
    if (typeof done !== 'function') throw new Error(`${name} ${done.refused}: ${done.message}`)
    return done
  }
  const says = (chart: string): ChartSays => {
    const at = file.charts.find(chart),
      files = isRefusal(at) ? undefined : file.charts.files(at),
      found = files === undefined ? undefined : openChart(files)
    if (found?.kind !== 'editable') throw new Error(`There is no chart ${chart}`)
    return chartSays(found.chart)
  }
  return { ask: perform, run, says, links: () => file.margin.links }
}
function inDeck(linked: Context['linked']): Shown {
  const deck = emptyDeck('Linked'),
    context = shelfContext(linked)
  const file = shown(deck, (name, input) => {
    const ready = deckType.listed(name)?.prepare(deck, input, context)
    if (ready === undefined) throw new Error(name)
    if (isRefusal(ready)) return ready
    const done = ready.run(deck)
    if (isRefusal(done)) return done
    const back = deckType.inverses.find((i) => i.name === done.edit)
    return () => {
      if (back !== undefined) putBack(back, deck, done.recorded)
    }
  })
  for (let i = 0; i < 2; i++) file.run('addSlide', { layout: 'Title Only', where: 'end' })
  return file
}
function inBook(linked: Context['linked']): Shown {
  const book = emptyWorkbook('Linked'),
    context = shelfContext(linked)
  return shown(chartsRead(book), (name, input) => {
    const ready = sheetType.listed(name)?.prepare(book, input, context)
    if (ready === undefined) throw new Error(name)
    if (isRefusal(ready)) return ready
    const done = ready.run(book)
    if (isRefusal(done)) return done
    const back = sheetType.inverses.find((i) => i.name === done.edit)
    return () => {
      if (back !== undefined) putBack(back, book, done.recorded)
    }
  })
}
function inDocument(linked: Context['linked']): Shown {
  const text = emptyDocument('Linked'),
    context = shelfContext(linked)
  return shown(chartsInText(text), (name, input) => {
    const ready = docType.listed(name)?.prepare(text, input, context)
    if (ready === undefined) throw new Error(name)
    if (isRefusal(ready)) return ready
    const done = ready.run(text)
    if (isRefusal(done)) return done
    const back = docType.inverses.find((i) => i.name === done.edit)
    return () => {
      if (back !== undefined) putBack(back, text, done.recorded)
    }
  })
}
const files = [
  { name: 'a deck', open: inDeck, place: { on: 'Slide 1' }, chart: 'Slide 1/Growth' },
  { name: 'a workbook', open: inBook, place: { on: 'Sheet1!F2' }, chart: 'Sheet1!Growth' },
  { name: 'a document', open: inDocument, place: { where: 'end' }, chart: 'chart 1' },
] as const
const series = {
  artifact,
  labels: 'Sheet1!A2:A4',
  series: [
    { name: '=Sheet1!B1', values: 'Sheet1!B2:B4' },
    { name: 'Machines', values: 'Sheet1!C2:C4' },
  ],
}

describe.each(files)('charts linked to a spreadsheet in $name', ({ open, place, chart }) => {
  const add = (file: Shown, kind: string, data: object): void => {
    file.run('addChart', { ...place, kind, name: 'Growth', title: 'Growth', data })
  }
  it('H03 H16 solves a blank opening total back from an anchor and refreshes it without writing to the source', () => {
    const from = source(),
      file = open(from.linked)
    from.run('setCells', {
      at: 'Sheet1!A2',
      values: [
        ['Opening', null],
        ['Sales', 30],
        ['Returns', -5],
        ['Cost', -15],
        ['End', 110],
      ],
    })
    add(file, 'bridge', { artifact, labels: 'Sheet1!A2:A6', series: [{ name: 'Step', values: 'Sheet1!B2:B6' }] })
    const before = file.says(chart)
    expect(before.rows[0]).toEqual(['Opening', '100', 'yes'])
    expect(before.notes.join(' ')).toContain('calculated')
    from.set('B6', 120)
    const undo = file.run('updateLinks', { links: 'all' })
    expect(file.says(chart).rows[0]).toEqual(['Opening', '110', 'yes'])
    undo()
    expect(file.says(chart)).toEqual(before)
  })
  it('H03 takes new numbers, labels and names from the source, keeps the look, and can be undone', () => {
    const from = source(),
      file = open(from.linked)
    add(file, 'column', series)
    file.run('setSeries', { chart, series: 'Cloud', colour: '#C00000' })
    const before = file.says(chart),
      marks = file.links().map((l) => l.mark)
    from.set('B3', 77)
    from.set('A4', 'FY2026')
    from.set('B1', 'Software')
    from.set('C1', 'Ignored')
    expect(() => file.run('updateLinks', { links: 'all' })).toThrow()
    expect(file.says(chart)).toEqual(before)
    const undo = file.run('updateLinks', { links: [chart], oldIsFine: true })
    expect(file.says(chart)).toMatchObject({
      columns: ['Label', 'Software', 'Machines'],
      rows: [
        ['FY2023', '10', '5'],
        ['FY2024', '77', '6'],
        ['FY2026', '30', '7'],
      ],
    })
    expect(file.links().map((l) => l.mark)).not.toEqual(marks)
    undo()
    expect(file.says(chart)).toEqual(before)
    expect(file.links().map((l) => l.mark)).toEqual(marks)
  })
  it('H03 takes a whole table again, also one whose rows are the series, and one with more rows', () => {
    const from = source(),
      file = open(from.linked)
    add(file, 'line', { artifact, range: 'Sheet1!A1:C4', seriesIn: 'columns' })
    from.set('C2', 99)
    file.run('updateLinks', { links: [chart] })
    expect(file.says(chart).rows[0]).toEqual(['FY2023', '10', '99'])
    file.run('setChartData', { chart, data: { artifact, range: 'Sheet1!A1:C4', seriesIn: 'rows' } })
    from.set('C2', 42)
    file.run('updateLinks', { links: 'all' })
    expect(file.says(chart)).toMatchObject({
      columns: ['Label', 'FY2023', 'FY2024', 'FY2025'],
      rows: [
        ['Cloud', '10', '20', '30'],
        ['Devices', '42', '6', '7'],
      ],
    })
  })
  it('H03 keeps a name that was given here, the order of the series and a series without a link', () => {
    const from = source(),
      file = open(from.linked)
    add(file, 'column', series)
    file.run('setSeries', { chart, series: 'Cloud', name: 'Our cloud' })
    file.run('addSeries', { chart, data: { series: [{ name: 'Plan', values: [1, 2, 3] }] } })
    file.run('moveSeries', { chart, series: 'Plan', to: 1 })
    from.set('B1', 'Software')
    from.set('B2', 11)
    from.set('C2', 55)
    file.run('updateLinks', { links: 'all' })
    expect(file.says(chart)).toMatchObject({
      columns: ['Label', 'Plan', 'Our cloud', 'Machines'],
      rows: [
        ['FY2023', '1', '11', '55'],
        ['FY2024', '2', '20', '6'],
        ['FY2025', '3', '30', '7'],
      ],
    })
  })
  it('H03 works out a bridge, a football field and the growth again', () => {
    const from = source(),
      file = open(from.linked)
    add(file, 'bridge', { artifact, labels: 'Sheet1!A2:A4', series: [{ name: 'Step', values: 'Sheet1!D2:D4' }] })
    from.set('D3', -30)
    file.run('updateLinks', { links: 'all' })
    const fresh = open(from.linked)
    add(fresh, 'bridge', { artifact, labels: 'Sheet1!A2:A4', series: [{ name: 'Step', values: 'Sheet1!D2:D4' }] })
    expect(file.says(chart)).toEqual(fresh.says(chart))
    const field = open(from.linked),
      range = {
        artifact,
        labels: 'Sheet1!A2:A4',
        series: [
          { name: 'Low', values: 'Sheet1!C2:C4' },
          { name: 'High', values: 'Sheet1!B2:B4' },
        ],
      }
    add(field, 'football_field', range)
    from.set('B2', 70)
    field.run('updateLinks', { links: 'all' })
    const again = open(from.linked)
    add(again, 'football_field', range)
    expect(field.says(chart)).toEqual(again.says(chart))
  })
  it('H03 binds four explicit bubble roles, refreshes sizes and labels and restores the previous points on undo', () => {
    const from = source(),
      file = open(from.linked)
    const points = [
      { name: 'Revenue', x: 'Sheet1!B2:B4', y: 'Sheet1!C2:C4', size: 'Sheet1!E2:E4', texts: 'Sheet1!A2:A4' },
    ]
    from.run('setCells', { at: 'Sheet1!E2', values: [[4], [8], [12]] })
    add(file, 'bubble', { points: [{ name: 'Revenue', x: [1, 2], y: [7, 8], size: [4, 6] }] })
    expect(file.ask('setChartData', { chart, data: { artifact, range: 'Sheet1!A1:C4' } })).toHaveProperty('refused')
    file.run('setChartData', { chart, data: { artifact, points } })
    file.run('setSeries', { chart, series: 'Revenue', colour: '#C00000' })
    const before = file.says(chart)
    from.set('E3', 77)
    from.set('A4', 'FY2026')
    expect(file.ask('updateLinks', { links: [chart] })).toHaveProperty('refused')
    expect(file.says(chart)).toEqual(before)
    const undo = file.run('updateLinks', { links: [chart], oldIsFine: true })
    const after = file.says(chart)
    expect(after).not.toEqual(before)
    expect(JSON.stringify(after.rows)).toContain('77')
    expect(JSON.stringify(after.rows)).toContain('FY2026')
    const fresh = open(from.linked)
    add(fresh, 'bubble', { artifact, points })
    expect(after.rows).toEqual(fresh.says(chart).rows)
    undo()
    expect(file.says(chart)).toEqual(before)
  })
  it('H03 takes new points into a scatter chart', () => {
    const from = source(),
      file = open(from.linked)
    add(file, 'scatter', { artifact, points: [{ name: '=Sheet1!D1', x: 'Sheet1!B2:B4', y: 'Sheet1!C2:C4' }] })
    from.set('B2', 12)
    from.set('C3', 60)
    file.run('updateLinks', { links: 'all' })
    const fresh = open(from.linked)
    add(fresh, 'scatter', { artifact, points: [{ name: '=Sheet1!D1', x: 'Sheet1!B2:B4', y: 'Sheet1!C2:C4' }] })
    expect(file.says(chart)).toEqual(fresh.says(chart))
  })
  it('H03 says no when the source is gone, when a number became empty, and when a linked range lost a column', () => {
    const from = source(),
      file = open(from.linked)
    add(file, 'column', series)
    const before = file.says(chart)
    from.set('B3', null)
    expect(file.ask('updateLinks', { links: 'all' })).toHaveProperty(
      'message',
      expect.stringContaining('now empty or holds an error'),
    )
    from.reading.gone = true
    expect(file.ask('updateLinks', { links: 'all' })).toHaveProperty('refused')
    expect(file.ask('updateLinks', { links: [chart] })).toHaveProperty('refused')
    expect(file.says(chart)).toEqual(before)
    const second = source(),
      table = open(second.linked)
    add(table, 'column', { artifact, range: 'Sheet1!A1:C4', seriesIn: 'columns' })
    second.run('deleteColumns', { columns: 'Sheet1!B:B' })
    expect(table.ask('updateLinks', { links: 'all' })).toHaveProperty(
      'message',
      expect.stringContaining('does not have the same columns'),
    )
  })
})
describe('links of copied charts', () => {
  it('H03 copies the links of a chart with its slide, its shape and its own copy, and each copy follows the source', () => {
    const from = source(),
      file = inDeck(from.linked)
    file.run('addChart', { on: 'Slide 1', kind: 'column', name: 'Growth', title: 'Growth', data: series })
    file.run('duplicateSlide', { slide: 'Slide 1' })
    file.run('copyShapes', { shapes: ['Slide 1/Growth'], to: 'Slide 3' })
    from.set('B2', 1234)
    file.run('updateLinks', { links: ['Slide 2/Growth', 'Slide 3/Growth'] })
    expect([1, 2, 3].map((n) => file.says(`Slide ${n}/Growth`).rows[0]?.[1])).toEqual(['10', '1,234', '1,234'])
    const each = file.links().length / 3
    expect(new Set(file.links().map((l) => l.at)).size).toBe(3)
    expect(each).toBe(4)
  })
  it('H03 copies the links of a chart in a document, and leaves a deleted one alone', () => {
    const from = source(),
      file = inDocument(from.linked)
    file.run('addChart', { where: 'end', kind: 'column', title: 'Growth', data: series })
    file.run('copyChart', { chart: 'chart 1', where: 'start' })
    from.set('B2', 1234)
    file.run('updateLinks', { links: ['chart 1'] })
    expect([1, 2].map((n) => file.says(`chart ${n}`).rows[0]?.[1])).toEqual(['1,234', '10'])
    file.run('deleteBlocks', { blocks: ['paragraph 1'], linksMayGo: true })
    from.set('B2', 99)
    file.run('updateLinks', { links: 'all' })
    expect(file.says('chart 1').rows[0]?.[1]).toBe('99')
  })
  it('H03 copies the links of a chart with its sheet', () => {
    const from = source(),
      file = inBook(from.linked)
    file.run('addChart', { on: 'Sheet1!F2', kind: 'column', name: 'Growth', title: 'Growth', data: series })
    file.run('copySheet', { sheet: 'Sheet1', name: 'Copy' })
    file.run('copyChart', { chart: 'Sheet1!Growth', to: 'Sheet1!F30' })
    from.set('B2', 1234)
    file.run('updateLinks', { links: 'all' })
    expect([file.says('Copy!Growth').rows[0]?.[1], file.links().length]).toEqual(['1,234', 12])
    file.run('deleteSheet', { sheet: 'Copy' })
    expect(file.links()).toHaveLength(8)
  })
})
