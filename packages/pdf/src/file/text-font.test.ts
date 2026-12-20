import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { plan } from './positioned-text.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function inventory(bytes: Uint8Array) {
  const raw = new TextDecoder().decode(bytes)
  const refs = Array.from(raw.matchAll(/\/Font << \/AO (\d+) 0 R/g), (m) => Number(m[1]))
  expect(refs).toHaveLength(2)
  expect(refs[0]).toBe(refs[1])
  const start = Number(/startxref\n(\d+)/.exec(raw)?.[1])
  const xref = raw.slice(start).split('\n')
  expect(xref[0]).toBe('xref')
  const offset = Number(xref[(refs[0] ?? 0) + 2]?.split(' ')[0])
  expect(raw.slice(offset)).toMatch(/^\d+ 0 obj\n<< \/Type \/Font \/Subtype \/Type1 \/BaseFont \/Courier /)
  expect(raw.match(/\/BaseFont \/Courier /g)).toHaveLength(1)
  return refs[0]
}
it('L09 enumerates a shared Courier font by cross-reference after editing independent page stories twice [cap:PD-08]', () => {
  const draft = done(done(openPdf(plan('written'))).edit('editor', shelfContext()))
  expect(draft.setTextBox({ revision: 0, page: 1, size: 10, box: { x: 0, y: 0, width: 60, height: 12 }, text: 'First' })).toBe(1)
  const saved = done(draft.save()), firstFont = inventory(saved)
  const next = done(done(openPdf(saved)).edit('editor', shelfContext()))
  expect(next.setTextBox({ revision: 0, id: 'p_4g0R', text: 'Next' })).toBe(1)
  const after = done(next.save())
  expect(inventory(after)).toBe(firstFont)
  expect(done(openPdf(after)).textBoxes().map((story) => story.text)).toEqual(['First', 'Next'])
  expect(next.undo()).toBe(2)
  expect(next.save()).toEqual(saved)
})
