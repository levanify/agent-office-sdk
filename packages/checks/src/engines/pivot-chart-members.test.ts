import { isRefusal, type Refusal } from '@office/core'
import { openChart } from '@office/draw'
import { chartsRead, openSnapshot, workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { seriesPoints } from '../charts/points-of-series.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
type Book = ReturnType<typeof workbooks.create>
const chart = 'Summary!Trend'
const refresh = { edit: 'setPivot', at: 'Summary!B2' } as const
function marked() {
  let n = 0
  const host = {
    context: () => ({
      now: '2026-12-21T10:00:00.000Z',
      author: 'local',
      ids: { next: () => 'member' + ++n },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
  const book = workbooks.create('Sales', host)
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Region', 'Quarter', 'Sales'],
          ['East', 'Q1', 4],
          ['North', 'Q1', 12],
          ['West', 'Q1', 29],
          ['East', 'Q2', 2],
          ['West', 'Q2', 8],
        ],
      },
      { edit: 'setTable', name: 'Sales', range: 'Sheet1!A1:C6' },
      { edit: 'addSheet', name: 'Summary' },
    ]),
  )
  done(
    book.edit([
      { ...refresh, source: 'Sales', rows: 'Region', columns: 'Quarter', values: 'Sales', aggregate: 'sum' },
      {
        edit: 'addChart',
        name: 'Trend',
        on: 'Summary!H1',
        kind: 'column',
        title: 'Sales',
        data: { range: 'Summary!B3:D6' },
      },
    ]),
  )
  done(book.edit([{ ...refresh, chart }]))
  done(
    book.edit([
      { edit: 'setSeries', chart, series: 'Q2', points: [{ point: 'West', colour: '#D73C78', label: 'West launch' }] },
    ]),
  )
  return { book, host }
}
function marks(book: Book, series = 'Q2') {
  const { charts } = chartsRead(openSnapshot(done(book.save())))
  const id = done(charts.find(chart))
  const files = charts.files(id)
  if (files === undefined) throw new Error('Missing chart')
  const opened = openChart(files)
  if (opened.kind === 'kept') throw new Error(opened.why)
  const { plot } = opened.chart.spec
  if (plot.kind !== 'axes') throw new Error('Missing axes')
  expect(plot.groups.flatMap((g) => g.series.map((s) => s.name?.text))).toContain(series)
  return seriesPoints(opened.chart, series).map((point) => {
    const [index, ...parts] = point.split(' ')
    return [plot.rows.labels.levels[0]?.[Number(index)], ...parts]
  })
}
const west = [['West', 'colour', 'label']]
it('S11 H14 keeps point colors and labels on their row when a bound pivot sorts, filters and reopens [cap:SH-56] [cap:CMD-SPREADSHEET-SET-PIVOT]', () => {
  const { book, host } = marked()
  try {
    expect(marks(book)).toEqual(west)
    done(book.edit([{ ...refresh, rowOrder: 'largest' }]))
    expect(done(book.outline(chart)).outline[0]?.title).toContain('West | 29 | 8')
    expect(marks(book)).toEqual(west)
    done(book.undo())
    expect(marks(book)).toEqual(west)
    done(book.redo())
    expect(marks(book)).toEqual(west)
    const reopened = workbooks.open(done(book.save()), host)
    try {
      done(reopened.edit([{ ...refresh, rowOrder: 'label', filter: { field: 'Region', members: ['North', 'West'] } }]))
      expect(marks(reopened)).toEqual(west)
      done(reopened.edit([{ ...refresh, moveTo: 'Summary!B12' }]))
      expect(marks(reopened)).toEqual(west)
      expect(reopened.exportOffice()).toMatchObject({ refused: 'unsupported' })
    } finally {
      reopened.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('S11 H14 does not give a new pivot column the previous series point marks [cap:SH-56] [cap:CMD-SPREADSHEET-SET-PIVOT]', () => {
  const { book } = marked()
  try {
    expect(marks(book)).toEqual(west)
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!B5', values: [['Q3'], ['Q3']] }, refresh]))
    expect(marks(book, 'Q3')).toEqual([])
    done(book.undo())
    expect(marks(book)).toEqual(west)
    done(book.redo())
    expect(marks(book, 'Q3')).toEqual([])
  } finally {
    book.dispose()
  }
})
it('S11 H14 does not give a new pivot row the previous member point marks [cap:SH-56] [cap:CMD-SPREADSHEET-SET-PIVOT]', () => {
  const { book } = marked()
  try {
    expect(marks(book)).toEqual(west)
    done(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A4', values: [['York']] },
        { edit: 'setCells', at: 'Sheet1!A6', values: [['York']] },
        refresh,
      ]),
    )
    expect(marks(book)).toEqual([])
    done(book.undo())
    expect(marks(book)).toEqual(west)
  } finally {
    book.dispose()
  }
})
