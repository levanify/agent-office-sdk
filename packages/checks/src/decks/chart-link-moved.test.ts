import { Schema } from 'effect'
import { Address, Amount, ArtifactId, OpenArtifact, UserText, type Context } from '@office/core'
import { changed, deck, emptyDeck, saveSnapshot } from '@office/deck'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'

const artifact = 'a_model',
  labels = ['Q1', 'Q2']
const sheet: Record<string, readonly (readonly (string | number)[])[]> = {
  'Model!B2:C2': [[34, 40]],
  'Model!D2:E2': [[47, 55]],
  'Model!B3:C3': [[12, 14]],
  'Model!A1:C3': [
    ['Quarter', 'North', 'South'],
    ['Q1', 34, 12],
    ['Q2', 40, 14],
  ],
  'Model!A1:C4': [
    ['Quarter', 'North', 'South'],
    ['Q1', 34, 12],
    ['Q2', 40, 14],
    ['Q3', 47, 15],
  ],
}
const linked: Context['linked'] = (id, address) => ({
  artifact: Schema.decodeUnknownSync(ArtifactId)(id),
  address: Schema.decodeUnknownSync(Address)(address),
  revision: 2,
  old: false,
  mark: 'm',
  format: undefined,
  rows: (sheet[address] ?? []).map((row) =>
    row.map((v) =>
      typeof v === 'number'
        ? { kind: 'number', number: Schema.decodeUnknownSync(Amount)(v) }
        : { kind: 'text', text: Schema.decodeUnknownSync(UserText)(v) },
    ),
  ),
  shown: (sheet[address] ?? []).map((row) => row.map(String)),
})
function replace(data: object, next: object) {
  const file = new OpenArtifact(deck, saveSnapshot(emptyDeck('Sales'))),
    context = shelfContext(linked)
  const run = (edit: string, input: object) => {
    const done = file.request([{ edit, ...input }], context, { now: context.now, fresh: 'no' })
    if ('refusal' in done) throw Error(done.refusal.message)
    return changed(file.reader, done, { read: new Set(), most: 50 }).notes
  }
  run('addSlide', { where: 'end', layout: 'Blank' })
  run('addChart', { kind: 'column', on: 'Slide 1', name: 'Sales', data })
  const notes = run('setChartData', { chart: 'Slide 1/Sales', data: next })
  return { notes: notes.join(' '), links: file.reader.margin.links.map((l) => l.address) }
}
const north = (values: string | readonly number[]) => ({ name: 'North', values }),
  south = (values: string | readonly number[]) => ({ name: 'South', values })

it('D12 says nothing about a link that moves to other cells or another workbook [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const data = { artifact, labels, series: [north('Model!B2:C2')] }
  expect(replace(data, { ...data, series: [north('Model!D2:E2')] })).toEqual({ notes: '', links: ['Model!D2:E2'] })
  expect(replace(data, { ...data, artifact: 'a_budget' })).toEqual({ notes: '', links: ['Model!B2:C2'] })
})
it('D12 says nothing when a linked table grows by a row or is given as one range for each series [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const table = { artifact, range: 'Model!A1:C3' }
  expect(replace(table, { artifact, range: 'Model!A1:C4' })).toEqual({ notes: '', links: ['Model!A1:C4'] })
  const ranges = { artifact, labels, series: [north('Model!B2:C2'), south('Model!B3:C3')] }
  expect(replace(ranges, table)).toEqual({ notes: '', links: ['Model!A1:C3'] })
})
it('D12 names the series that loses its link while the link of another one moves [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const data = { artifact, labels, series: [north('Model!B2:C2'), south('Model!B3:C3')] }
  const { notes, links } = replace(data, { artifact, labels, series: [north('Model!D2:E2'), south([12, 14])] })
  expect(links).toEqual(['Model!D2:E2'])
  expect(notes).toContain('Removed 1 workbook link: South from Model!B3:C3')
  expect(notes).not.toContain('North')
})
it('D12 names the series that keeps typed numbers after a linked table is replaced [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const { notes, links } = replace(
    { artifact, range: 'Model!A1:C3' },
    { artifact, labels, series: [north('Model!B2:C2'), south([12, 14])] },
  )
  expect(links).toEqual(['Model!B2:C2'])
  expect(notes).toContain('South from Model!A1:C3')
})
