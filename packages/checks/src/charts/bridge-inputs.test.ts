import { Schema } from 'effect'
import { Address, ArtifactId, isRefusal, type Context } from '@office/core'
import { chartReply, shelfContext } from '@office/draw'
import { emptyWorkbook, sheet, valueAt } from '@office/sheet'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

const cells = [
  ['Item', 'Step'],
  ['Start', 100],
  ['Price', 20],
  ['Subtotal', null],
  ['Volume', 15],
  ['Close', null],
]
const convert = { series: 'all', kind: 'column' }
function linkedBridge(table = false, turn: readonly object[] = [convert], names?: readonly number[]) {
  const book = emptyWorkbook('Source')
  function put(at: string, values: readonly (readonly (string | number | null)[])[]) {
    const ready = sheet.listed('setCells')?.prepare(book, { at, values }, shelfContext())
    if (!ready || isRefusal(ready) || isRefusal(ready.run(book))) throw Error('Source refused')
  }
  put('Sheet1!A1', names === undefined ? cells : cells.map((r, i) => (i === 0 ? r : [names[i - 1] ?? 0, r[1] ?? null])))
  const linked: Context['linked'] = (id, address) => {
    const v = valueAt(book, address)
    return v === undefined
      ? undefined
      : {
          ...v,
          address: Schema.decodeUnknownSync(Address)(address),
          artifact: Schema.decodeUnknownSync(ArtifactId)(id),
          revision: 1,
        }
  }
  const data = table
    ? { artifact: 'a_model', range: 'Sheet1!A1:B6' }
    : { artifact: 'a_model', labels: 'Sheet1!A2:A6', series: [{ name: 'Step', values: 'Sheet1!B2:B6' }] }
  const c = chartIn.deck({ kind: 'bridge', totals: [1, 3, 5], data }, linked)
  const before = c.files()
  for (const one of turn) c.run('setSeries', one)
  return {
    notes: chartReply(before, c.files(), 'Cash'),
    c: c.twin(),
    set: (at: string, v: number | null) => put('Sheet1!' + at, [[v]]),
    rows: (before: string, values: readonly (string | number | null)[]) => {
      const ready = sheet
        .listed('insertRows')
        ?.prepare(book, { before: 'Sheet1!' + before, values: [values] }, shelfContext())
      if (!ready || isRefusal(ready)) throw Error(JSON.stringify(ready))
      const done = ready.run(book)
      if (isRefusal(done)) throw Error(JSON.stringify(done))
    },
  }
}

it('H02 leaves a new blank step blank when a linked total moves [cap:TC05]', () => {
  const { c, rows } = linkedBridge()
  rows('6', ['Mix', null])
  expect(c.ask('updateLinks', { links: 'all' })).not.toHaveProperty('refused')
  expect(c.says().rows.slice(-2)).toEqual([
    ['Mix', 'missing'],
    ['Close', 'missing'],
  ])
})
it('H02 follows new input steps before a linked movement or a linked total [cap:TC05]', () => {
  for (const before of ['5', '6']) {
    const { c, rows } = linkedBridge(false, [{ series: 'all', kind: 'line' }])
    rows(before, ['Mix', 7])
    const reply = c.ask('updateLinks', { links: 'all' })
    expect('refused' in reply ? reply.refused : c.says().rows.find((row) => row[0] === 'Mix')).toEqual(['Mix', '7'])
    expect(c.says().rows.at(-1)).toEqual(['Close', 'missing'])
  }
})
it('H02 keeps the original range when a row is inserted above a linked table [cap:TC05]', () => {
  const { c, rows } = linkedBridge(true)
  rows('1', ['Outside', 9])
  expect(c.ask('updateLinks', { links: 'all' })).not.toHaveProperty('refused')
  expect(c.says().rows[0]).toEqual(['Start', '100'])
})
it('H02 carries a price refresh through linked columns and scatter [cap:TC05]', () => {
  const { c, set } = linkedBridge(false, [convert, { series: 'all', kind: 'scatter' }], [2020, 2021, 2022, 2023, 2024])
  set('B3', 25)
  const reply = c.ask('updateLinks', { links: 'all' })
  expect('refused' in reply ? reply.refused : c.says().rows[1]?.at(-1)).toBe('25')
})
it('H02 names blank rows without claiming stale totals when the values come from a workbook [cap:TC05]', () => {
  const { notes } = linkedBridge()
  expect(notes.join(' ')).toContain('3, 5')
})
it('H02 keeps a converted decimal subtotal to fifteen significant figures [cap:TC05]', () => {
  const c = chartIn.deck({
    kind: 'bridge',
    totals: [1, 3],
    data: { labels: ['Open', 'Step', 'Close'], series: [{ name: 'Step', values: [0.1, 0.2, null] }] },
  })
  c.run('setSeries', convert)
  const { plot } = c.again().chart().spec
  expect(plot.kind === 'axes' ? plot.groups[0].series[0].values.values[2] : null).toBe(0.3)
})
