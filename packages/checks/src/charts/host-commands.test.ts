import { Schema } from 'effect'
import { Address, Amount, ArtifactId, UserText, type LinkedRange, type LinkedValue } from '@office/core'
import { expect, it } from 'vitest'
import { chartIn, plainData, type ChartAtWork } from './uploaded-chart.ts'

function second(work: ChartAtWork) {
  const { plot } = work.again().chart().spec
  if (plot.kind !== 'axes') throw new Error('Expected value axes')
  return plot.groups
    .filter((group) => group.on === 'second')
    .flatMap((group) => group.series.map((line) => line.name?.text))
    .sort((a, b) => (a ?? '').localeCompare(b ?? ''))
}

function comparison(work: ChartAtWork) {
  const add = work.run('addSeries', { straight: { at: 7, name: 'Budget' }, axis: 'second' })
  const result = second(work)
  expect(add.undo()).toBeUndefined()
  expect(second(work)).toEqual([])
  return result
}

function move(work: ChartAtWork) {
  work.run('addSeries', { straight: { averageOf: 'B', name: 'Mean' } })
  const change = work.run('setSeries', { series: 'B', kind: 'line', axis: 'second' })
  const result = second(work)
  expect(change.undo()).toBeUndefined()
  expect(second(work)).toEqual([])
  return result
}

function closeRing(work: ChartAtWork) {
  const prior = work.says()
  const change = work.ask('setChartStyle', { hole: 0 })
  expect(change).toHaveProperty('recorded')
  if ('refused' in change) throw new Error(change.message)
  const result = work.again().chart().spec.plot
  expect(change.undo()).toBeUndefined()
  expect(work.says()).toEqual(prior)
  return result
}

function linked(artifact: string, address: string): LinkedRange {
  const values =
    address === 'S!A1'
      ? ['id1']
      : address === 'S!A1:A2'
        ? ['id1', 'id2']
        : address === 'S!B1:B2'
          ? ['North', 'South']
          : [8, 9]
  const rows = values.map((value): readonly LinkedValue[] => [
    typeof value === 'string'
      ? { kind: 'text', text: Schema.decodeUnknownSync(UserText)(value) }
      : { kind: 'number', number: Schema.decodeUnknownSync(Amount)(value) },
  ])
  return {
    artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
    address: Schema.decodeUnknownSync(Address)(address),
    revision: 1,
    mark: address,
    format: undefined,
    rows,
    shown: values.map((value) => [String(value)]),
    old: false,
  }
}

function changeData(work: ChartAtWork) {
  const before = work.says()
  const data = { artifact: 'a_model', labels: 'S!B1:B2', series: [{ name: 'A', values: 'S!C1:C2' }] }
  expect(work.ask('setChartData', { data: { ...data, ids: 'S!A1' } })).toMatchObject({ refused: 'different_lengths' })
  expect(work.says()).toEqual(before)
  const change = work.run('setChartData', { data: { ...data, ids: 'S!A1:A2' } })
  const rows = work.again().says().rows
  expect(change.undo()).toBeUndefined()
  expect(work.says()).toEqual(before)
  return rows
}

it('H04 H16 deck reopens comparison on second axis [cap:CMD-DECK-ADD-SERIES]', () => {
  expect(comparison(chartIn.deck({ data: plainData }))).toEqual(['Budget'])
})

it('H04 H16 deck moves the derived mean with its source [cap:CMD-DECK-SET-SERIES]', () => {
  expect(move(chartIn.deck({ data: plainData }))).toEqual(['B', 'Mean'])
})

it('H04 H16 deck reopens a closed ring [cap:CMD-DECK-SET-CHART-STYLE]', () => {
  expect(closeRing(chartIn.deck({ kind: 'doughnut', data: plainData }))).toMatchObject({ kind: 'rings', hole: 0 })
})

it('H04 H16 deck refuses truncated IDs before updating linked data [cap:CMD-DECK-SET-CHART-DATA]', () => {
  expect(changeData(chartIn.deck({ data: plainData }, linked))).toEqual([
    ['North', '8'],
    ['South', '9'],
  ])
})

it('H04 H16 document reopens comparison on second axis [cap:CMD-DOCUMENT-ADD-SERIES]', () => {
  expect(comparison(chartIn.text({ data: plainData }))).toEqual(['Budget'])
})

it('H04 H16 document moves the derived mean with its source [cap:CMD-DOCUMENT-SET-SERIES]', () => {
  expect(move(chartIn.text({ data: plainData }))).toEqual(['B', 'Mean'])
})

it('H04 H16 document reopens a closed ring [cap:CMD-DOCUMENT-SET-CHART-STYLE]', () => {
  expect(closeRing(chartIn.text({ kind: 'doughnut', data: plainData }))).toMatchObject({ kind: 'rings', hole: 0 })
})

it('H04 H16 document refuses truncated IDs before updating linked data [cap:CMD-DOCUMENT-SET-CHART-DATA]', () => {
  expect(changeData(chartIn.text({ data: plainData }, linked))).toEqual([
    ['North', '8'],
    ['South', '9'],
  ])
})

it('H04 H16 spreadsheet reopens comparison on second axis [cap:CMD-SPREADSHEET-ADD-SERIES]', () => {
  expect(comparison(chartIn.sheet({ data: plainData }))).toEqual(['Budget'])
})

it('H04 H16 spreadsheet moves the derived mean with its source [cap:CMD-SPREADSHEET-SET-SERIES]', () => {
  expect(move(chartIn.sheet({ data: plainData }))).toEqual(['B', 'Mean'])
})

it('H04 H16 spreadsheet reopens a closed ring [cap:CMD-SPREADSHEET-SET-CHART-STYLE]', () => {
  expect(closeRing(chartIn.sheet({ kind: 'doughnut', data: plainData }))).toMatchObject({ kind: 'rings', hole: 0 })
})

it('H04 H16 spreadsheet refuses truncated IDs before updating linked data [cap:CMD-SPREADSHEET-SET-CHART-DATA]', () => {
  expect(changeData(chartIn.sheet({ data: plainData }, linked))).toEqual([
    ['North', '8'],
    ['South', '9'],
  ])
})
