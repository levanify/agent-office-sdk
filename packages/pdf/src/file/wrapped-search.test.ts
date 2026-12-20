import { isRefusal, type Refusal } from '@office/core'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { cropped } from './text-bounds.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('L09 finds a PDF word across a soft break with a separate physical rectangle for each glyph [cap:PD-10]', () => {
  const reader = done(openPdf(cropped('wrapped')))
  const results = done(reader.search({ query: 'alpha' }))
  expect(results).toHaveLength(1)
  expect(results[0]?.text).toBe('Alpha')
  expect(results[0]?.quads).toHaveLength(5)
  expect(results[0]?.quads[2]).toEqual([24, 10, 30, 10, 30, 20, 24, 20])
  expect(results[0]?.quads[3]).toEqual([12, 22, 18, 22, 18, 32, 12, 32])
  expect(reader.search({ query: 'haB' })).toEqual([])
})
