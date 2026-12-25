import { expect, it } from 'vitest'
import { accepts } from './what-fits.ts'

it('C09 lets a pattern replace fixed words only when it takes each of them', () => {
  const words = { type: ['string' as const], enum: ['rect', 'roundRect'] }
  expect(accepts({ type: ['string'], pattern: '^[a-z][A-Za-z]+$' }, words)).toBe(true)
  expect(accepts({ type: ['string'], pattern: '^[a-z]+$' }, words)).toBe(false)
  expect(accepts({ type: ['string'], pattern: '^[a-z][A-Za-z]+$' }, { type: ['string'] })).toBe(false)
})
