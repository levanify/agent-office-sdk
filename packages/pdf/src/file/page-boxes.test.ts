import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, type PdfDraft } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'

function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
interface BoxInput {
  readonly ids: readonly string[]
  readonly media: readonly number[]
  readonly crop: readonly number[]
  readonly scale: number
  readonly revision: number
}
interface Writer extends PdfDraft {
  readonly pageBoxes: (input: BoxInput) => number | Refusal
}
interface Indexed {
  readonly pageIndex: (options: { readonly media: true }) => readonly { readonly id: string }[] | Refusal
}
const edit = { ids: ['3 0 R'], media: [0, 0, 180, 120], crop: [10, 20, 100, 60], scale: 1.5, revision: 0 }
it('L09 saves physical and visible PDF rectangles at their original coordinates and restores the old boxes [cap:PD-25] [cap:CMD-PDF-PAGE-BOXES]', () => {
  const bytes = pageBytes(2, false, true, true)
  const doc = good(openPdf(bytes))
  const draft: Writer = good(doc.edit('editor', shelfContext()))
  expect(draft).toHaveProperty('pageBoxes')
  const prior: Indexed = doc
  expect(good(prior.pageIndex({ media: true }))).toMatchObject([
    { media: [0, 0, 200, 100], crop: [10, 20, 110, 70], unit: 2 },
    { media: [0, 0, 200, 100], crop: [0, 0, 200, 100], unit: 1 },
  ])
  expect(draft.pageBoxes(edit)).toBe(1)
  expect(draft.pageBoxes(edit)).toBe(1)
  expect(draft.pageBoxes({ ...edit, scale: 3 })).toHaveProperty('refused', 'changed_since')
  const saved = good(draft.save())
  const copy = good(openPdf(saved))
  const index: Indexed = copy
  expect(good(index.pageIndex({ media: true }))).toMatchObject([
    { media: edit.media, crop: edit.crop, unit: 1.5, angle: 90 },
    { media: [0, 0, 200, 100], crop: [0, 0, 200, 100], unit: 1 },
  ])
  expect(good(copy.render({ page: 1 }))).toMatchObject({
    matrix: [0, 1.5, 1.5, 0, -30, -15],
    drawing: { width: 60, height: 135 },
  })
  expect(copy.links()).toEqual(doc.links())
  expect(copy.bookmarks()).toEqual(doc.bookmarks())
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(bytes)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})
