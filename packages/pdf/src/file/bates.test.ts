import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, type PdfDraft } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'
function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
interface Input {
  readonly pages: 'all' | readonly string[]
  readonly prefix: string
  readonly start: number
  readonly padding: number
  readonly revision: number
}
interface Writer extends PdfDraft {
  readonly bates: (request: Input) => number | Refusal
}
const first: Input = { pages: ['4 0 R', '3 0 R'], prefix: 'DOC-', start: 99, padding: 4, revision: 0 }
it('L09 assigns consecutive PDF Bates labels in page order and retains them across insert, reorder and reopen [cap:PD-28] [cap:CMD-PDF-BATES]', () => {
  const original = pageBytes(2, true, false, false)
  const draft: Writer = good(good(openPdf(original)).edit('editor', shelfContext()))
  expect(draft).toHaveProperty('bates')
  expect(draft.bates({ ...first, pages: ['3 0 R', '3 0 R'] })).toHaveProperty('refused', 'invalid')
  expect(draft.bates({ ...first, pages: ['999 0 R'] })).toHaveProperty('refused', 'deleted')
  expect(draft.bates(first)).toBe(1)
  expect(draft.bates(first)).toBe(1)
  expect(draft.bates({ ...first, revision: 1 })).toHaveProperty('refused', 'changed_since')
  const bytes = good(draft.save())
  const doc = good(openPdf(bytes))
  expect(good(doc.search({ query: 'DOC-0099' }))).toMatchObject([{ page: 1 }])
  expect(good(doc.search({ query: 'DOC-0100' }))).toMatchObject([{ page: 2 }])
  expect(good(doc.search({ query: 'AB' }))).toHaveLength(1)
  expect(draft.insertPage({ revision: 1, after: null, size: { width: 240, height: 100 }, rotation: 180 })).toBe(2)
  expect(draft.movePages({ revision: 2, ids: ['4 0 R'], before: '3 0 R' })).toBe(3)
  const after = good(draft.save())
  const moved = good(openPdf(after))
  expect(good(moved.search({ query: 'DOC-0099' }))).toMatchObject([{ page: 3 }])
  expect(good(moved.search({ query: 'DOC-0100' }))).toMatchObject([{ page: 2 }])
  const id = good(moved.pageIndex())[0]?.id
  if (id === undefined) throw Error('Expected an inserted page')
  expect(draft.bates({ ...first, pages: [id], start: 100, revision: 3 })).toHaveProperty('refused', 'changed_since')
  expect(draft.bates({ ...first, pages: [id], start: 101, revision: 3 })).toBe(4)
  expect(good(good(openPdf(good(draft.save()))).search({ query: 'DOC-0101' }))).toMatchObject([{ page: 1 }])
  expect(draft.undo()).toBe(5)
  expect(draft.save()).toEqual(after)
  expect(draft.undo()).toBe(6)
  expect(draft.undo()).toBe(7)
  expect(draft.save()).toEqual(bytes)
  expect(draft.undo()).toBe(8)
  expect(draft.save()).toEqual(original)
  expect(draft.redo()).toBe(9)
  expect(draft.save()).toEqual(bytes)
})
