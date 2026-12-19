import { expect, it } from 'vitest'
import { traceOf } from '../read/trace.ts'
import { made } from './trying-edits.ts'

it.each([59, 60, 61, 100])('L05 reaches the uncited input at depth %i', (depth) => {
  const file = made({ S: { A1: 83, ...Object.fromEntries(Array.from({ length: depth }, (_, at) => [`A${at + 2}`, `=A${at + 1}`])) } })
  const found = traceOf(file.reader, { place: `S!A${depth + 1}`, only: 'no_source', limit: 10, after: undefined })
  expect(found).toMatchObject({ sources: [{ place: 'S!A1', value: '83', depth }] })
})
it.each([1999, 2000, 2001])('L05 visits every formula in a range of %i cells even when most do not match', (size) => {
  const cells = Object.fromEntries(Array.from({ length: size }, (_, at) => [`A${at + 1}`, at === size - 1 ? '=B1' : '=C1']))
  const file = made({ S: { ...cells, B1: 17, D1: `=SUM(A1:A${size})` } })
  const found = traceOf(file.reader, { place: 'S!D1', only: 'no_source', limit: 4, after: undefined })
  expect(found).toMatchObject({ sources: [{ place: 'S!B1', value: '17' }] })
})
it('L05 resumes an empty filtered page and reports completion only at the end', () => {
  const file = made({ S: { A5001: 33 } })
  const ask = { place: 'S!A1:A5001', only: 'no_source', limit: 1 } as const
  const first = traceOf(file.reader, { ...ask, after: undefined })
  expect(first).toMatchObject({ sources: [], complete: false, stopped: 'work_limit' })
  if ('next' in first) expect(traceOf(file.reader, { ...ask, after: first.next })).toMatchObject({ sources: [{ place: 'S!A5001' }], complete: true })
})
