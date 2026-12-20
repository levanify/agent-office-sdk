import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { replacements } from './replace-text.cases.ts'
import { plan } from './positioned-text.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const query = { query: 'AB', replacement: 'CD', policy: 'all' } as const
const bookmark = { revision: 0, entries: [{ page: 1, depth: 0, title: 'Start' }] }

it('L09 rejects an empty PDF history request without throwing or advancing the revision [cap:PD-13]', () => {
  const draft = done(done(openPdf(replacements())).edit('editor', shelfContext()))
  const request = { revision: 0, direction: 'undo', change: 'h_7' } as const
  expect(() => draft.historyStep(request)).not.toThrow()
  expect(draft.historyStep(request)).toHaveProperty('refused')
  expect(draft.historyStep({ ...request, revision: -1 })).toHaveProperty('refused', 'invalid')
  expect(draft.historyStep({ ...request, change: '7' })).toHaveProperty('refused', 'invalid')
  expect(draft.history()).toEqual({ revision: 0, undo: null, redo: null })
})
it('L09 reverses a multi-page PDF replacement after navigation and retries one history step only once [cap:PD-13]', () => {
  const bytes = replacements(), pdf = done(openPdf(bytes)), draft = done(pdf.edit('editor', shelfContext()))
  expect(draft.setBookmarks(bookmark)).toBe(1)
  const before = done(draft.save()), first = draft.history().undo
  expect(draft.replaceText(done(draft.previewReplace(query)))).toBe(2)
  const saved = done(draft.save()), current = draft.history().undo
  if (first === null || current === null) throw new Error('Expected two changes')
  expect(first.edit).toBe('setBookmarks')
  expect(current.edit).toBe('replaceText')
  expect(first.change).not.toBe(current.change)
  expect(done(pdf.navigate({ page: 2, zoom: 2 })).id).toBe('4 0 R')
  const undo = { direction: 'undo', revision: 2, change: current.change } as const
  expect(draft.historyStep({ ...undo, change: first.change })).toHaveProperty('refused', 'changed_since')
  expect(draft.historyStep(undo)).toBe(3)
  expect(draft.historyStep(undo)).toBe(3)
  expect(draft.history()).toEqual({ revision: 3, undo: first, redo: current })
  expect(draft.save()).toEqual(before)
  expect(done(done(openPdf(before)).search({ query: 'AB' }))).toHaveLength(4)
  const redo = { direction: 'redo', revision: 3, change: current.change } as const
  expect(draft.historyStep(redo)).toBe(4)
  expect(draft.historyStep(redo)).toBe(4)
  expect(draft.historyStep(undo)).toHaveProperty('refused', 'changed_since')
  expect(draft.save()).toEqual(saved)
  expect(done(done(openPdf(saved)).search({ query: 'CD' }))).toHaveLength(4)
  const reopened = done(done(openPdf(saved)).edit('editor', shelfContext()))
  expect(reopened.history()).toEqual({ revision: 0, undo: null, redo: null })
  expect(reopened.undo()).toHaveProperty('refused')
})
it('L09 keeps PDF redo through no-ops and failed edits but drops the branch after a new edit [cap:PD-13]', () => {
  const pdf = done(openPdf(plan())), context = shelfContext()
  const draft = done(pdf.edit('editor', context)), other = done(pdf.edit('editor', context))
  expect(draft.setBookmarks(bookmark)).toBe(1)
  expect(other.setBookmarks(bookmark)).toBe(1)
  const original = draft.history().undo
  if (original === null) throw new Error('Expected a bookmark change')
  expect(other.historyStep({ direction: 'undo', revision: 1, change: original.change })).toHaveProperty('refused', 'changed_since')
  expect(draft.undo()).toBe(2)
  expect(done(pdf.thumbnail({ page: 2, size: 100 })).id).toBe('4 0 R')
  expect(draft.setBookmarks({ revision: 2, entries: [] })).toBe(2)
  expect(draft.setBookmarks({ revision: 2, entries: [{ page: 3, depth: 0, title: 'Missing' }] })).toHaveProperty('refused')
  expect(draft.history().redo).toEqual(original)
  expect(draft.redo()).toBe(3)
  expect(draft.history().undo).toEqual(original)
  expect(draft.undo()).toBe(4)
  expect(draft.setTextBox({ revision: 4, page: 1, box: { x: 0, y: 0, width: 30, height: 10 }, size: 10, text: 'New' })).toBe(5)
  expect(draft.history().redo).toBeNull()
  expect(draft.history().undo?.change).not.toBe(original.change)
  expect(draft.historyStep({ direction: 'redo', revision: 5, change: original.change })).toHaveProperty('refused')
  expect(other.bookmarks()).toEqual(bookmark.entries)
  expect(draft.bookmarks()).toEqual([])
})
