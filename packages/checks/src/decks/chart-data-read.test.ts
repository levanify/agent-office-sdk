import { giving, isRefusal } from '@office/core'
import { read } from '@office/deck'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { TryDeck } from './try-deck.ts'

const payload = giving(
  Schema.Struct({ source: Schema.String, series: Schema.Array(giving(Schema.Struct({ name: Schema.String }).fields)) })
    .fields,
)
const place = 'Slide 1/Sales',
  exact = 'Chart data of ' + place
const chart = (data: unknown, kind = 'column') => {
  const f = new TryDeck()
  f.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    { edit: 'addChart', on: 'Slide 1', kind, name: 'Sales', data },
  )
  return f
}
function reply(file: TryDeck, at: string, limit = 20, after?: string) {
  const r = read(file.deck, { role: 'viewer', what: 'object', place: at, limit, after })
  expect(isRefusal(r) ? r.message : 'read').toBe('read')
  if (isRefusal(r)) throw Error(r.message)
  return r
}
const text = (file: TryDeck) => reply(file, place).objects?.[0]?.text
function inputs(file: TryDeck) {
  const data = reply(file, exact, 1)
  expect(data.next).toBeUndefined()
  expect(data.objects).toHaveLength(1)
  return Schema.decodeUnknownSync(payload)(JSON.parse(data.objects?.[0]?.text ?? ''))
}
it('H14 shows the source of rounded sales and reads all inputs without edits [cap:TC03]', () => {
  const labels = ['North', 'South', 'East', 'West'],
    series = [{ name: 'Sales', values: [47.36, -14.83, 0.019, 6] }],
    file = chart({ labels, series }),
    before = file.save()
  expect(text(file)).toContain('47.4')
  expect(text(file)).toContain(exact)
  expect(inputs(file)).toMatchObject({ source: 'chart', labels, series })
  expect(file.save()).toEqual(before)
})
it('H14 keeps blank, zero and duplicate categories in a single read past the normal row limit [cap:TC03]', () => {
  const labels = Array.from({ length: 201 }, (_, i) => (i === 1 ? 'A' : i === 0 ? 'A' : String(i))),
    series = [
      { name: 'Units', values: labels.map((_, i) => (i === 1 ? null : i)) },
      { name: 'Margin', values: labels.map((_, i) => (i % 2 === 0 ? 0.125 : -0.05)), format: '0.0%' },
    ]
  const file = chart({ labels, series })
  expect(text(file)).not.toContain(exact)
  expect(inputs(file)).toMatchObject({ labels, series: series.map(({ name, values }) => ({ name, values })) })
})
it('H14 retains both coordinates when two dots share x [cap:TC03]', () => {
  const points = [{ name: 'Peers', x: [2.17, 2.17], y: [8.101, 11.005] }]
  expect(inputs(chart({ points }, 'scatter'))).toMatchObject({ series: points })
})
it('H14 refuses a non-chart and warns only if a percent loses digits [cap:TC03]', () => {
  const f = chart({ labels: ['One', 'Two'], series: [{ name: 'Rate', values: [0.125, -0.05], format: '0.0%' }] })
  expect(text(f)).not.toContain(exact)
  expect(() => reply(f, 'Chart data of Slide 1')).toThrow()
  expect(
    text(chart({ labels: ['One', 'Two'], series: [{ name: 'Rate', values: [0.1251, -0.05], format: '0.0%' }] })),
  ).toContain(exact)
})
function formatted(format: string, value: number) {
  return chart({ labels: ['Empty', 'Actual'], series: [{ name: 'Sales', values: [null, value], format }] })
}
function pointedTo(format: string, value: number) {
  const f = formatted(format, value)
  expect(text(f)).toContain(exact)
  return inputs(f).series[0]
}
it('H14 points to the exact chart data for a hidden zero beside a blank [cap:TC03]', () => {
  expect(pointedTo('0;-0;;', 0)).toMatchObject({ values: [null, 0] })
})
it('H14 points to the exact chart data for a hidden negative beside a blank [cap:TC03]', () => {
  expect(pointedTo('0;;', -5)).toMatchObject({ values: [null, -5] })
})
it('H14 points to the exact chart data for a literal beside a blank [cap:TC03]', () => {
  expect(pointedTo('"n/a"', 1500)).toMatchObject({ values: [null, 1500] })
})
it('H14 points to the exact chart data for an approximate fraction beside a blank [cap:TC03]', () => {
  expect(pointedTo('# ?/?', 0.3333)).toMatchObject({ values: [null, 0.3333] })
})
it('H14 points to the exact chart data for a shortened text number beside a blank [cap:TC03]', () => {
  expect(pointedTo('@', 0.123456789012)).toMatchObject({ values: [null, 0.123456789012] })
})
it('H14 points to the exact chart data for a single optional digit beside a blank [cap:TC03]', () => {
  expect(pointedTo('#', 0)).toMatchObject({ values: [null, 0] })
})
it('H14 stays quiet for displayed integers, exact fractions and an exact text number [cap:TC03]', () => {
  for (const [format, value] of [
    ['0;-0;;', 12],
    ['0;-0;;', -3],
    ['# ?/?', 2.25],
    ['# ?/8', 0.125],
    ['@', 0.125],
    ['0', 0],
  ] as const)
    expect(text(formatted(format, value))).not.toContain(exact)
})
