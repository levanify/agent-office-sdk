import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { replacements } from './replace-text.cases.ts'
import { physicalPage } from './physical-page.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const query = { query: 'AB', replacement: 'CD', policy: 'all' } as const
const next = { ...query, policy: 'next', from: { runId: 'r_5g0R', offset: 2 } } as const

it('L09 refuses a final incompatible PDF match without throwing or partially replacing earlier hits [cap:PD-12] [cap:PD-12-EXT]', () => {
  const bytes = replacements('limited'), editor = done(done(openPdf(bytes)).edit('editor', shelfContext()))
  expect(() => editor.previewReplace(query)).not.toThrow()
  expect(editor.previewReplace(query)).toHaveProperty('refused', 'unsupported')
  expect(editor.save()).toEqual(bytes)
  expect(editor.undo()).toHaveProperty('refused')
  expect(done(editor.previewReplace(next)).hits.map((hit) => hit.start)).toEqual([3])
})
it('L09 previews a rotated PDF selection with its existing font and rejects a changed width [cap:PD-12]', () => {
  const pdf = done(physicalPage(1, true, true)), editor = done(pdf.edit('editor', shelfContext()))
  const plan = done(editor.previewReplace({ ...query, replacement: 'BA' }))
  expect(plan).toMatchObject({ revision: 0, scope: 'imported', hits: [{ runId: 'r_5g0R', start: 0, end: 2, page: 1, text: 'AB', font: 'Helvetica', size: 10, advance: 11 }] })
  expect(plan.hits[0]?.quads).toEqual(done(pdf.search({ query: 'AB' }))[0]?.quads)
  expect(editor.previewReplace({ ...query, replacement: 'AA' })).toHaveProperty('refused', 'unsupported')
  expect(editor.replaceText(plan)).toBe(1)
  const saved = done(openPdf(done(editor.save())))
  expect(saved.bookmarks()).toEqual(pdf.bookmarks())
  expect(done(saved.search({ query: 'BA' }))).toHaveLength(1)
})
it('L09 replaces the next imported occurrence and all remaining hits in one reversible PDF change [cap:PD-12] [cap:PD-12-EXT]', () => {
  const bytes = replacements(), reader = done(openPdf(bytes)), draft = done(reader.edit('editor', shelfContext())), other = done(reader.edit('editor', shelfContext()))
  const first = done(draft.previewReplace(next))
  expect(first.hits[0]?.quads[0]).toEqual([38, 52, 44, 52, 44, 62, 38, 62])
  expect(draft.replaceText(first)).toBe(1)
  expect(draft.replaceText(first)).toBe(1)
  const once = done(draft.save())
  expect(draft.editableText().map((run) => run.text)).toEqual(['AB CD ab', 'AB BA'])
  const all = done(draft.previewReplace(query))
  expect(all.hits.map(({ page, start, text }) => [page, start, text])).toEqual([[1, 0, 'AB'], [1, 6, 'ab'], [2, 0, 'AB']])
  expect(draft.replaceText(all)).toBe(2)
  expect(draft.replaceText(all)).toBe(2)
  expect(draft.replaceText(first)).toHaveProperty('refused', 'changed_since')
  const saved = done(draft.save()), copy = done(openPdf(saved))
  expect(copy.search({ query: 'AB' })).toEqual([])
  expect(done(copy.search({ query: 'CD' }))).toHaveLength(4)
  expect(draft.undo()).toBe(3)
  expect(draft.save()).toEqual(once)
  expect(draft.redo()).toBe(4)
  expect(draft.save()).toEqual(saved)
  expect(other.save()).toEqual(bytes)
})
it('L09 rejects overlapping, missing, altered and stale PDF hits and keeps no-op replacements out of history [cap:PD-12] [cap:PD-12-EXT]', () => {
  const bytes = replacements('overlap'), draft = done(done(openPdf(bytes)).edit('editor', shelfContext()))
  expect(draft.previewReplace({ ...query, query: 'ABA', replacement: 'XYZ' })).toHaveProperty('refused')
  expect(draft.previewReplace({ ...query, query: 'ZZ' })).toHaveProperty('refused')
  const noop = done(draft.previewReplace({ ...query, caseSensitive: true, replacement: 'AB' }))
  expect(draft.replaceText(noop)).toBe(0)
  expect(draft.undo()).toHaveProperty('refused')
  const plan = done(draft.previewReplace(query))
  expect(draft.replaceText({ ...plan, hits: plan.hits.slice(1) })).toHaveProperty('refused')
  expect(draft.replaceText({ ...plan, hits: plan.hits.map((hit) => ({ ...hit, size: 99 })) })).toHaveProperty('refused')
  expect(draft.save()).toEqual(bytes)
  expect(draft.setBookmarks({ revision: 0, entries: [{ page: 1, depth: 0, title: 'Keep' }] })).toBe(1)
  expect(draft.replaceText(plan)).toHaveProperty('refused', 'changed_since')
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(bytes)
})
