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
  readonly header: string
  readonly footer: string
  readonly number: { readonly start: number; readonly padding: number }
  readonly revision: number
}
interface Writer extends PdfDraft {
  readonly pageFurniture: (input: Input) => number | Refusal
}
const template: Input = {
  pages: 'all',
  header: 'Audit',
  footer: 'Page {page}/{pages}',
  number: { start: 7, padding: 2 },
  revision: 0,
}
it('L09 inserts a page into a PDF with running headers and refreshes counters while keeping page references [cap:PD-26] [cap:CMD-PDF-PAGE-FURNITURE]', () => {
  const original = pageBytes(2, false, true, true)
  const draft: Writer = good(good(openPdf(original)).edit('editor', shelfContext()))
  expect(draft).toHaveProperty('pageFurniture')
  expect(draft.pageFurniture(template)).toBe(1)
  expect(draft.pageFurniture(template)).toBe(1)
  expect(draft.pageFurniture({ ...template, header: 'April' })).toHaveProperty('refused', 'changed_since')
  const prior = good(draft.save())
  const disk = (bytes: Uint8Array) => Buffer.from(bytes).toString('latin1')
  expect(disk(prior)).toContain('(Page 08/2) Tj')
  expect(draft.insertPage({ revision: 1, after: '3 0 R', size: { width: 200, height: 100 }, rotation: 0 })).toBe(2)
  const saved = good(draft.save())
  const source = disk(saved)
  expect(source.match(/\(Audit\) Tj/g)).toHaveLength(3)
  expect(source).toContain('(Page 07/3) Tj')
  expect(source).toContain('(Page 08/3) Tj')
  expect(source).toContain('(Page 09/3) Tj')
  expect(source).not.toContain('(Page 08/2) Tj')
  const reopened = good(openPdf(saved))
  expect(reopened.count).toBe(3)
  expect(reopened.links()).toMatchObject([{ page: 1, target: 3 }])
  expect(reopened.bookmarks()).toMatchObject([{ page: 1 }])
  expect(draft.undo()).toBe(3)
  expect(draft.save()).toEqual(prior)
  expect(draft.undo()).toBe(4)
  expect(draft.save()).toEqual(original)
  expect(draft.redo()).toBe(5)
  expect(draft.redo()).toBe(6)
  expect(draft.save()).toEqual(saved)
})
