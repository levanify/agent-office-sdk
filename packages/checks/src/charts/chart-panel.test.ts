import { isRefusal, type RawEdit } from '@office/core'
import { shelfContext, type ChartKind, type HasCharts } from '@office/draw'
import {
  addSeries,
  chartFacts,
  chartInkFor,
  dataOfGrid,
  firstNumbers,
  moveSeries,
  pastedInto,
  removeSeries,
  setAxis,
  setChartData,
  setChartStyle,
  setChartText,
  setFinanceParts,
  setSeries,
  shownInk,
  type ChartFacts,
} from '@office/draw/editor'
import { deck as deckType, emptyDeck, layoutsOf } from '@office/deck'
import { chartsRead, emptyWorkbook, sheet as sheetType } from '@office/sheet'
import { describe, expect, it } from 'vitest'

interface Charted {
  readonly chart: string
  readonly run: (...edits: readonly RawEdit[]) => ChartFacts
}
const factsOf = (file: HasCharts, name: string): ChartFacts => {
  const at = file.charts.find(name),
    facts = isRefusal(at) ? undefined : chartFacts(file, at)
  if (facts === undefined) throw new Error(`There is no ${name}`)
  return facts
}
function onSlide(kind: ChartKind, data: unknown): Charted {
  const deck = emptyDeck('Plan'),
    context = shelfContext(),
    chart = 'Slide 1/Chart 1'
  const run = (...edits: readonly RawEdit[]): ChartFacts => {
    for (const { edit, ...input } of edits) {
      const ready = deckType.listed(edit)?.prepare(deck, input, context),
        done = ready === undefined || isRefusal(ready) ? ready : ready.run(deck)
      if (done === undefined || isRefusal(done)) throw new Error(`${edit}: ${done?.message ?? 'there is no such edit'}`)
    }
    return factsOf(deck, chart)
  }
  const layout = layoutsOf(deck).find((l) => l.type === 'blank')?.name ?? layoutsOf(deck)[0]?.name ?? ''
  run({ edit: 'addSlide', layout, where: 'end' }, { edit: 'addChart', on: 'Slide 1', kind, data })
  return { chart, run }
}
const table = [
  ['Year', 'Cloud', 'Devices', 'Step'],
  ['2021', 120, 80, 200],
  ['2022', 150, 70, 30],
  ['2023', 190, 65, 230],
]
function onSheet(kind: ChartKind, data: unknown): Charted {
  const book = emptyWorkbook('Charts'),
    context = shelfContext(),
    chart = 'Sheet1!Chart 1'
  const run = (...edits: readonly RawEdit[]): ChartFacts => {
    for (const { edit, ...input } of edits) {
      const ready = sheetType.listed(edit)?.prepare(book, input, context),
        done = ready === undefined || isRefusal(ready) ? ready : ready.run(book)
      if (done === undefined || isRefusal(done)) throw new Error(`${edit}: ${done?.message ?? 'there is no such edit'}`)
    }
    return factsOf(chartsRead(book), chart)
  }
  run({ edit: 'setCells', at: 'Sheet1!A1', values: table }, { edit: 'addChart', on: 'Sheet1!F2', kind, data })
  return { chart, run }
}
const names = (facts: ChartFacts): readonly string[] => facts.series.map((s) => s.name)

describe('the panel that changes a chart', () => {
  it('D12 says back what it changed: title, legend, labels, axes, look, and every series', () => {
    for (const { chart, run } of [
      onSlide('column', firstNumbers.table),
      onSheet('column', { range: 'Sheet1!A1:C4' }),
    ]) {
      const facts = run(
        setChartText(chart, { title: 'Growth', legend: 'bottom', labels: { shows: ['value'] }, table: true }),
        setAxis(chart, 'values', {
          least: 0,
          most: 400,
          every: 50,
          format: '#,##0',
          unit: 1000,
          unitShown: true,
          gridlines: 'none',
          log: null,
        }),
        setAxis(chart, 'labels', { title: 'Year', backwards: true, labels: 'low' }),
        setChartStyle(chart, { gap: 70, overlap: 10, blanks: 'zero' }),
        setSeries(chart, 2, {
          kind: 'line',
          axis: 'second',
          colour: { theme: 'accent4' },
          width: 3,
          dash: 'dashed',
          markers: 'diamond',
          smooth: true,
        }),
        setSeries(chart, 1, {
          name: 'One',
          colour: '#1F3864',
          labels: { shows: ['value'], place: 'inside_end', format: '0.0' },
        }),
      )
      expect(facts).toMatchObject({
        title: 'Growth',
        legend: 'bottom',
        table: true,
        blanks: 'zero',
        gap: 70,
        overlap: 10,
        kind: 'mixed',
        axes: {
          labels: { title: 'Year', backwards: true, labels: 'low', numbers: false },
          values: {
            least: 0,
            most: 400,
            every: 50,
            format: '#,##0',
            unit: 1000,
            grid: false,
            numbers: true,
            log: false,
          },
          second_values: { numbers: true },
        },
      })
      expect(facts.series[1]).toMatchObject({
        kind: 'line',
        axis: 'second',
        ink: { theme: 'accent4' },
        width: 3,
        dash: 'dashed',
        marker: 'diamond',
        smooth: true,
      })
      expect(facts.series[0]).toMatchObject({
        name: 'One',
        ink: '#1F3864',
        labels: ['value'],
        labelPlace: 'inside_end',
        labelFormat: '0.0',
      })
    }
  })
  it('D12 adds, moves and deletes a series, and an average follows its series', () => {
    const { chart, run } = onSlide('line', firstNumbers.table)
    expect(names(run(addSeries(chart, { straight: { averageOf: 1, name: 'Mean' } })))).toEqual([
      'Series 1',
      'Series 2',
      'Mean',
    ])
    expect(names(run(moveSeries(chart, 2, 1)))).toEqual(['Series 2', 'Series 1', 'Mean'])
    const left = run(removeSeries(chart, 1))
    expect(names(left)).toEqual(['Series 1', 'Mean'])
    expect([left.grid.heads, names(run(setChartData(chart, dataOfGrid(left.grid))))]).toEqual([
      ['', 'Series 1'],
      ['Series 1', 'Mean'],
    ])
  })
  it('D12 writes back exactly the numbers it shows, for every kind with a table of its own', () => {
    const kinds = [
      ['column', firstNumbers.table],
      ['pie', firstNumbers.one],
      ['bridge', firstNumbers.bridge],
      ['football_field', firstNumbers.football_field],
      ['stacked_with_totals', firstNumbers.table],
      ['growth_line', firstNumbers.one],
      ['scatter', firstNumbers.points],
      ['bubble', firstNumbers.bubbles],
    ] as const
    for (const [kind, data] of kinds) {
      const { chart, run } = onSlide(kind, data),
        before = run(),
        same = run(setChartData(chart, dataOfGrid(before.grid)))
      expect({ kind, grid: same.grid }).toEqual({ kind, grid: before.grid })
      const changed = {
        ...before.grid,
        rows: before.grid.rows.map((row, r) => row.map((cell, c) => (r === 0 && c === 1 ? '5.5' : cell))),
      }
      expect({ kind, rows: run(setChartData(chart, dataOfGrid(changed))).grid.rows }).toEqual({
        kind,
        rows: changed.rows,
      })
    }
  })
  it('D12 changes the totals of a bridge by its bars, also when two bars have one name', () => {
    const { chart, run } = onSlide('bridge', {
      labels: ['Start', 'Change', 'Change', 'End'],
      series: [{ name: 'Step', values: [100, 30, -12, 118] }],
    })
    expect(run().totals).toEqual([1, 4])
    expect(run(setFinanceParts(chart, { totals: [1, 3, 4] })).totals).toEqual([1, 3, 4])
  })
  it('D12 changes the growth arrow: its two ends and the years between them', () => {
    const { chart, run } = onSlide('growth_line', firstNumbers.one)
    expect(run().growth).toMatchObject({ series: 1, from: 1, to: 3 })
    expect(run(setFinanceParts(chart, { growth: { series: 1, from: 2 } })).growth).toMatchObject({ from: 2, to: 3 })
    expect(run(setFinanceParts(chart, { growth: { series: 1, periods: 2.5 } })).growth).toMatchObject({ periods: 2.5 })
  })
  it('D12 has no facts for a chart that is not there', () => {
    expect(chartFacts({ ...chartsRead(emptyWorkbook('None')) }, 'nothing')).toBeUndefined()
  })
  it('D12 pastes a block of cells into the numbers, and adds the rows it needs', () => {
    expect(
      pastedInto(
        [
          ['a', '1'],
          ['b', '2'],
        ],
        { row: 1, column: 0 },
        'x\t5\r\ny\t6\r\n',
      ),
    ).toEqual([
      ['a', '1'],
      ['x', '5'],
      ['y', '6'],
    ])
    expect(pastedInto([['a', '1']], { row: 0, column: 1 }, '7\t8')).toEqual([['a', '7']])
  })
  it('D12 keeps a colour of the theme as one, and any other colour as it is', () => {
    const theme = [
      { name: 'dark1', colour: '#000000' },
      { name: 'accent1', colour: '#1F5EFF' },
    ]
    expect([chartInkFor(theme, '#1f5eff'), chartInkFor(theme, '#123456')]).toEqual([{ theme: 'accent1' }, '#123456'])
    expect([shownInk(theme, { theme: 'dark1' }), shownInk(theme, '#ABCDEF'), shownInk(theme, undefined)]).toEqual([
      '#000000',
      '#abcdef',
      undefined,
    ])
  })
})

it('D12 H14 reports fitted series and error amounts in deck and workbook panels after editing and clearing', () => {
  for (const { chart, run } of [onSlide('line', firstNumbers.table), onSheet('column', { range: 'Sheet1!A1:C4' })]) {
    const result = run(setSeries(chart, 1, { fit: 'linear', errors: { percent: 5 } }))
    expect(result.series[0]).toMatchObject({ analysis: { fits: ['linear'], errors: { percent: 5 } } })
    expect(result.notes.join(' ')).toContain('5%')
    expect(run(setSeries(chart, 1, { errors: { fixed: 10 } })).series[0]).toMatchObject({
      analysis: { fits: ['linear'], errors: { fixed: 10 } },
    })
    expect(run(setSeries(chart, 1, { fit: null, errors: null })).series[0]?.analysis).toEqual({ fits: [] })
  }
})

it('D12 S03 keeps both error amounts with their point when a slide is reordered or a source row is removed', () => {
  const slide = onSlide('line', { labels: ['May', 'June', 'July'], series: [{ name: 'Sales', values: [14, 12, 18] }] })
  const sheet = onSheet('column', { range: 'Sheet1!A1:C4' })
  const errors = { plus: [1, 2, 3], minus: [3, 5, 7] }
  for (const { chart, run } of [slide, sheet])
    expect(run(setSeries(chart, 1, { errors })).series[0]?.analysis.errors).toEqual(errors)
  const changed = slide.run(
    setChartData(slide.chart, { labels: ['July', 'June', 'May'], series: [{ name: 'Sales', values: [18, 12, 14] }] }),
  )
  expect(changed.series[0]?.analysis.errors).toEqual({ plus: [3, 2, 1], minus: [7, 5, 3] })
  const shorter = sheet.run({ edit: 'deleteRows', rows: 'Sheet1!3:3' })
  expect(shorter.series[0]?.analysis.errors).toEqual({ plus: [1, 3], minus: [3, 7] })
})

it('H07 edits bubble sizing independently of the data and text size [cap:TC14]', () => {
  const { chart, run } = onSlide('bubble', { points: [{ x: [1, 2], y: [2, 1], size: [1, 4] }] })
  expect(run()).toMatchObject({ bubbleSize: 'area', bubbleScale: 60 })
  expect(run(setChartStyle(chart, { bubbleSize: 'diameter', bubbleScale: 120 }))).toMatchObject({
    bubbleSize: 'diameter',
    bubbleScale: 120,
  })
  expect(run(setChartStyle(chart, { size: 18 }))).toMatchObject({ bubbleSize: 'diameter', bubbleScale: 120 })
})
