import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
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
it('L09 keeps search inside logical PDF lines after empty rows and several wraps [cap:PD-10]', () => {
  const draft = done(done(openPdf(cropped())).edit('editor', shelfContext()))
  expect(draft.setTextBox({ revision: 0, page: 1, box: { x: 0, y: 0, width: 80, height: 45 }, size: 10, text: 'AB\n\nCDEFGH\nI' })).toBe(1)
  expect(draft.setTextBounds({ revision: 1, id: 'p_3g0R', box: { x: 0, y: 0, width: 12, height: 70 }, fit: 'wrap' })).toBe(2)
  const reader = done(openPdf(done(draft.save())))
  expect(done(reader.search({ query: 'DEFG' }))[0]?.quads.map((quad) => [quad[0], quad[1]])).toEqual([[6, 24], [0, 36], [6, 36], [0, 48]])
  expect(reader.search({ query: 'BC' })).toEqual([])
  expect(reader.search({ query: 'HI' })).toEqual([])
})
