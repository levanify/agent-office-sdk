import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { layered } from './layer-visibility.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('L09 refuses a layer draft with missing or unbalanced marks even when hidden on screen [cap:PD-07]', () => {
  for (const body of ['/OC /B BDC', '/OC /Unknown BDC EMC', 'EMC', '/OC /B BDC /OC /A BDC EMC']) {
    const pdf = done(openPdf(layered({ body })))
    expect(pdf.edit('editor', shelfContext())).toHaveProperty('refused', 'invalid')
  }
})
it('L09 never includes a hidden image in media and refuses to reveal a missing resource [cap:PD-07]', () => {
  const pdf = done(openPdf(layered({ body: '/OC /B BDC /Lost Do EMC' })))
  expect(done(pdf.render({ page: 1 })).media.size).toBe(0)
  expect(done(pdf.thumbnail({ page: 1, size: 80 })).media.size).toBe(0)
  expect(pdf.render({ page: 1, intent: 'print' })).toHaveProperty('refused')
  expect(pdf.edit('editor', shelfContext())).toHaveProperty('refused')
})
