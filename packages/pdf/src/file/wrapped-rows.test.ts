import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { cropped } from './text-bounds.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('L09 keeps search inside logical PDF lines after empty rows and several wraps [cap:PD-10]', () => {
  const draft = done(done(openPdf(cropped())).edit('editor', shelfContext()))
  expect(draft.setTextBox({ revision: 0, page: 1, box: { x: 0, y: 0, width: 80, height: 46 }, size: 10, text: 'AB\n\nCDEFGH\nI' })).toBe(1)
  expect(draft.setTextBounds({ revision: 1, id: 'p_3g0R', box: { x: 0, y: 0, width: 12, height: 70 }, fit: 'wrap' })).toBe(2)
  const reader = done(openPdf(done(draft.save())))
  expect(done(reader.search({ query: 'DEFG' }))[0]?.quads.map((quad) => [quad[0], quad[1]])).toEqual([[6, 24], [0, 36], [6, 36], [0, 48]])
  expect(reader.search({ query: 'BC' })).toEqual([])
  expect(reader.search({ query: 'HI' })).toEqual([])
})
