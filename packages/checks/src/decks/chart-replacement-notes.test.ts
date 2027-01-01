import { Schema } from 'effect'
import { Address, Amount, ArtifactId, OpenArtifact, UserText, type Context } from '@office/core'
import { changed, deck, emptyDeck, saveSnapshot } from '@office/deck'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'

const labels = ['Q1', 'Q2', 'Q3', 'Q4'],
  name = 'North',
  values = [34, 40, 47, 55],
  chart = 'Slide 1/Sales',
  artifact = 'a_model'
const linked: Context['linked'] = (id, address) => {
  const data = address === 'Model!A2' ? [name] : address === 'Model!B1:E1' ? labels : values
  return {
    artifact: Schema.decodeUnknownSync(ArtifactId)(id),
    address: Schema.decodeUnknownSync(Address)(address),
    revision: 2,
    old: false,
    mark: 'm',
    format: undefined,
    rows: [
      data.map((v) =>
        typeof v === 'number'
          ? { kind: 'number', number: Schema.decodeUnknownSync(Amount)(v) }
          : { kind: 'text', text: Schema.decodeUnknownSync(UserText)(v) },
      ),
    ],
    shown: [data.map(String)],
  }
}
function replace(data: object, next: object, kind = 'column') {
  const file = new OpenArtifact(deck, saveSnapshot(emptyDeck('Sales'))),
    context = shelfContext(linked)
  const run = (edit: string, input: object) => {
    const done = file.request([{ edit, ...input }], context, { now: context.now, fresh: 'no' })
    if ('refusal' in done) throw Error(done.refusal.message)
    return changed(file.reader, done, { read: new Set(), most: 50 }).notes
  }
  run('addSlide', { where: 'end', layout: 'Blank' })
  run('addChart', { kind, on: 'Slide 1', name: 'Sales', data })
  const notes = run('setChartData', { chart, data: next })
  return { notes: notes.join(' '), links: file.reader.margin.links.map((l) => l.address) }
}

it('D12 warns when a single number replaces five series and twenty categories [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const rows = Array.from({ length: 20 }, (_, i) => 'Q' + String(i + 1))
  const series = ['North', 'South', 'East', 'West', 'Harbour'].map((name, j) => ({
    name,
    values: rows.map((_, i) => i + j),
  }))
  const { notes } = replace(
    { labels: rows, series },
    { labels: ['Q3'], series: [{ name: 'West', values: [24] }] },
    'stacked_column',
  )
  expect(notes).toContain(chart)
  expect(notes).toContain('99 numbers')
  expect(notes).toContain('19 of 20 categories')
  for (const old of ['North', 'South', 'East', 'Harbour']) expect(notes).toContain(old)
  expect(notes).not.toContain('West')
})
it('D12 counts removed values including zero and excludes blanks [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const data = { labels, series: [{ name, values: [0, null, 2, 3] }] }
  expect(replace(data, { labels: labels.slice(2), series: [{ name, values: [2, 3] }] }).notes).toMatch(
    /1 number.*2 of 4 categories/,
  )
  expect(replace(data, { labels, series: [{ name, values: [0, null, null, 3] }] }).notes).toContain('1 number')
})
it('D12 counts both coordinates of lost scatter points [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const { notes } = replace(
    { points: [{ name, x: [1, 2, 3], y: [4, 5, 6] }] },
    { points: [{ name, x: [2], y: [7] }] },
    'scatter',
  )
  expect(notes).toContain('4 numbers')
  expect(notes).toContain('2 of 3 points')
})
it('D12 reports every severed range including series names and category labels [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const data = { artifact, labels: 'Model!B1:E1', series: [{ name: '=Model!A2', values: 'Model!B2:E2' }] }
  const { notes, links } = replace(data, { labels, series: [{ name, values }] })
  expect(links).toEqual([])
  for (const part of [chart, 'North', 'Model!A2', 'Model!B1:E1', 'Model!B2:E2']) expect(notes).toContain(part)
  expect(notes).not.toContain('numbers are gone')
  expect(replace(data, data).notes).toBe('')
})
it('D12 keeps range identity through a rename and reports a link lost from one of two series [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const first = { name, values: 'Model!B2:E2' },
    other = { name: 'South', values: 'Model!B3:E3' }
  const data = { artifact, labels, series: [first, other] }
  const { notes, links } = replace(data, {
    artifact,
    labels,
    series: [
      { name, values },
      { ...other, name: 'New' },
    ],
  })
  expect(links).toEqual(['Model!B3:E3'])
  expect(notes).toContain('North')
  expect(notes).toContain('Model!B2:E2')
  expect(notes).not.toContain('Model!B3:E3')
})
it('D12 accepts new names and corrected amounts quietly [cap:CMD-DECK-SET-CHART-DATA]', () => {
  expect(
    replace(
      { labels, series: [{ name, values }] },
      { labels: ['New', ...labels.slice(1)], series: [{ name: 'New', values: [42, 40, 47, 55] }] },
    ),
  ).toEqual({ notes: '', links: [] })
})
