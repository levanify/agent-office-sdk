import { isRefusal } from '@office/core'
import { read } from '@office/deck'
import { expect, it } from 'vitest'
import { TryDeck } from './try-deck.ts'

const place = 'Slide 1/Sales',
  exact = 'Chart data of ' + place
function sales(format: string, value: number) {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    {
      edit: 'addChart',
      on: 'Slide 1',
      kind: 'column',
      name: 'Sales',
      data: { labels: ['Empty', 'Actual'], series: [{ name: 'Sales', values: [null, value], format }] },
    },
  )
  return file
}
function text(file: TryDeck, at: string) {
  const reply = read(file.deck, { role: 'viewer', what: 'object', place: at, limit: 1, after: undefined })
  expect(isRefusal(reply) ? reply.message : 'read').toBe('read')
  return isRefusal(reply) ? '' : (reply.objects?.[0]?.text ?? '')
}
function pointedTo(format: string, value: number) {
  const file = sales(format, value)
  expect(text(file, place)).toContain(exact)
  return text(file, exact)
}
it('H14 points to the exact chart data when thousands are shown as units [cap:TC03]', () => {
  expect(pointedTo('0.0,', 1500)).toContain('[null,1500]')
})
it('H14 points to the exact chart data when millions carry a letter [cap:TC03]', () => {
  expect(pointedTo('0.0,,"m"', 2500000)).toContain('[null,2500000]')
})
it('H14 points to the exact chart data when a loss is shown without its minus [cap:TC03]', () => {
  expect(pointedTo('0;0', -5)).toContain('[null,-5]')
  expect(pointedTo('General;General', -5)).toContain('[null,-5]')
})
it('H14 stays quiet for a visible minus, a loss in brackets and an exact percentage [cap:TC03]', () => {
  for (const [format, value] of [
    ['0', -5],
    ['0;-0', -5],
    ['#,##0;(#,##0)', -5],
    ['0;"−"0', -5],
    ['#,##0', 1234567],
    ['0%', 0.5],
  ] as const)
    expect(text(sales(format, value), place)).not.toContain(exact)
})
