import { isRefusal } from '@office/core'
import { read, saveSnapshot } from '@office/deck'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { TryDeck, reopened } from './try-deck.ts'

const chart = 'Slide 1/Sales',
  exact = 'Chart data of ' + chart
const data = Schema.Struct({
  labels: Schema.Array(Schema.Union([Schema.String, Schema.Finite, Schema.Null])),
  series: Schema.Array(
    Schema.Struct({ name: Schema.String, values: Schema.mutable(Schema.Array(Schema.NullOr(Schema.Finite))) }),
  ),
  totals: Schema.optional(Schema.Array(Schema.Finite)),
  outerLabels: Schema.optional(Schema.Array(Schema.Array(Schema.NullOr(Schema.String)))),
})
function text(f: TryDeck, place: string) {
  const result = read(f.deck, { role: 'viewer', what: 'object', place, limit: 1, after: undefined })
  if (isRefusal(result)) throw Error(result.message)
  return result.objects?.[0]?.text ?? ''
}
function change(
  kind: string,
  values: readonly (readonly (number | null)[])[],
  names: readonly string[],
  totals?: readonly number[],
  outerLabels?: readonly (readonly (string | null)[])[],
) {
  const f = new TryDeck()
  const labels = values[0]?.map((_, i) => 'Day ' + String(i + 1)) ?? []
  const series = values.map((v, i) => ({ name: names[i], values: v, format: '0.0' }))
  f.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    {
      edit: 'addChart',
      on: 'Slide 1',
      ...(kind === 'pareto' ? { kind: 'combo', pareto: {} } : { kind }),
      name: 'Sales',
      data: { labels, series, outerLabels },
      ...(totals ? { totals } : {}),
    },
  )
  const copy = new TryDeck(saveSnapshot(reopened(f.deck)))
  expect(text(copy, chart)).toContain(exact)
  const before = Schema.decodeUnknownSync(data)(JSON.parse(text(copy, exact)))
  expect(before.series.map((s) => s.values)).toEqual(values)
  expect(before.totals).toEqual(totals)
  expect(before.outerLabels).toEqual(outerLabels)
  const first = before.series[0]
  if (!first) throw Error('Missing first series')
  first.values[0] = 11.456
  copy.does({
    edit: 'setChartData',
    chart,
    data: { labels: before.labels, series: before.series, outerLabels: before.outerLabels },
  })
  const saved = new TryDeck(saveSnapshot(reopened(copy.deck)))
  const after = Schema.decodeUnknownSync(data)(JSON.parse(text(saved, exact)))
  expect(after).toEqual(before)
  return after.series.map((s) => s.values)
}
it('H14 returns original steps and total rows instead of calculated columns [cap:TC03]', () => {
  expect(change('bridge', [[10.123, -3, null, 2, null]], ['Step'], [1, 3, 5])).toEqual([[11.456, -3, null, 2, null]])
})
it('H14 reads both ends of a football field without helper bars [cap:TC03]', () => {
  expect(
    change(
      'football_field',
      [
        [10.123, 20],
        [15, 23],
      ],
      ['Low', 'High'],
    ),
  ).toEqual([
    [11.456, 20],
    [15, 23],
  ])
})
it('H14 sends high, low and close back in price order [cap:TC03]', () => {
  expect(
    change(
      'high_low_close',
      [
        [10.123, 20],
        [6, 15],
        [9, 18],
      ],
      ['High', 'Low', 'Close'],
    ),
  ).toEqual([
    [11.456, 20],
    [6, 15],
    [9, 18],
  ])
})
it('H14 reads the amounts of a treemap after saving [cap:TC03]', () => {
  expect(change('treemap', [[10.123, 6, 1]], ['Sales'])).toEqual([[11.456, 6, 1]])
})
it('H14 retains gauge limits when the dial value changes [cap:TC03]', () => {
  expect(change('gauge', [[10.123, 0, 100]], ['Value'])).toEqual([[11.456, 0, 100]])
})
it('H14 omits calculated shares from the inputs of a Pareto chart [cap:TC03]', () => {
  expect(change('pareto', [[10.123, 6, 1]], ['Sales'])).toEqual([[11.456, 6, 1]])
})
it('H14 returns the outer labels of a sunburst in input order [cap:TC03]', () => {
  expect(
    change('sunburst', [[10.123, 6, 1]], ['Sales'], undefined, [
      ['East', null, 'West'],
      ['A', 'B', 'C'],
    ]),
  ).toEqual([[11.456, 6, 1]])
})
it('H14 sends the original funnel values back without rounding [cap:TC03]', () => {
  expect(change('funnel', [[10.123, 6, 1]], ['Sales'])).toEqual([[11.456, 6, 1]])
})
