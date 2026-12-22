import { seriesPoints } from '../charts/points-of-series.ts'
import { chartInFile } from '../charts/uploaded-chart.ts'
import { given, sheetWith } from './changed-in-office.ts'
import type { Caller } from './test-office.ts'

export const chart = 'Sheet1!Trend'
export const refresh = { edit: 'setPivot', at: 'Sheet1!F2' } as const
export async function placed(boss: Caller, shared: string) {
  const id = await sheetWith(
    boss,
    'Regions',
    [
      ['Region', 'Quarter', 'Sales'],
      ['East', 'Q1', 4],
      ['North', 'Q1', 12],
      ['West', 'Q1', 29],
      ['East', 'Q2', 2],
      ['West', 'Q2', 8],
    ],
    shared,
  )
  await boss.edit(id, [
    { edit: 'setTable', name: 'Sales', range: 'Sheet1!A1:C6' },
    { ...refresh, source: 'Sales', rows: 'Region', columns: 'Quarter', values: 'Sales', aggregate: 'sum' },
    {
      edit: 'addChart',
      on: 'Sheet1!K1',
      name: 'Trend',
      title: 'Sales',
      kind: 'column',
      data: { range: 'Sheet1!F3:H6' },
    },
  ])
  await boss.edit(id, [{ ...refresh, chart }])
  await boss.edit(id, [
    { edit: 'setSeries', chart, series: 'Q2', points: [{ point: 'West', colour: '#D73C78', label: 'West launch' }] },
  ])
  return id
}
export async function marked(boss: Caller, id: string) {
  const file = chartInFile.sheet(await given(boss, id, { numbersOnly: true }), chart)
  return { order: file.says().rows.map((row) => row[0]), points: seriesPoints(file.chart(), 'Q2') }
}
export const largest = { order: ['West', 'North', 'East'], points: ['0 colour label'] }
export const initial = { order: ['East', 'North', 'West'], points: ['2 colour label'] }
