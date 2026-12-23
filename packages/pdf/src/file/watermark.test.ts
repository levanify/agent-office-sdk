import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, type PdfDraft } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'
const fonts = await loadFonts(
  (name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)),
  ['Liberation Mono'],
)
const face = fonts.face({ family: 'Liberation Mono', bold: false, italic: false })
function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
interface Input {
  readonly pages: 'all' | readonly string[]
  readonly layer: 'background' | 'foreground'
  readonly asset: { readonly text: string } | { readonly image: string } | null
  readonly opacity: number
  readonly revision: number
}
interface Writer extends PdfDraft {
  readonly watermark: (request: Input) => number | Refusal
}
const back: Input = { pages: 'all', layer: 'background', asset: { text: 'DRAFT' }, opacity: 0.2, revision: 0 }
const front: Input = {
  ...back,
  pages: ['3 0 R'],
  layer: 'foreground',
  asset: { text: 'REVIEW' },
  opacity: 0.55,
  revision: 1,
}
it('L09 keeps original PDF text selectable on rotated watermarked pages and removes only the chosen layer [cap:PD-27] [cap:CMD-PDF-WATERMARK]', () => {
  const original = pageBytes(2, true, true, true)
  const before = good(openPdf(original, face))
  const initial = good(before.search({ query: 'AB' }))
  expect(initial).toHaveLength(1)
  const draft: Writer = good(before.edit('editor', shelfContext()))
  expect(draft).toHaveProperty('watermark')
  expect(draft.watermark(back)).toBe(1)
  expect(draft.watermark(back)).toBe(1)
  expect(draft.watermark({ ...front, revision: 0 })).toHaveProperty('refused', 'changed_since')
  const lower = good(draft.save())
  expect(draft.watermark(front)).toBe(2)
  const both = good(draft.save())
  const disk = Buffer.from(both).toString('latin1')
  expect(disk).toContain('/ca 0.2')
  expect(disk).toContain('/ca 0.55')
  expect(disk.match(/\(DRAFT\) Tj/g)).toHaveLength(2)
  expect(disk.match(/\(REVIEW\) Tj/g)).toHaveLength(1)
  const doc = good(openPdf(both, face))
  expect(good(doc.search({ query: 'AB' }))).toEqual(initial)
  const view = JSON.stringify(good(doc.render({ page: 1 })).drawing.instructions)
  expect(view.indexOf('DRAFT')).toBeGreaterThan(0)
  expect(view.indexOf('"text":"A"')).toBeGreaterThan(view.indexOf('DRAFT'))
  expect(view.indexOf('REVIEW')).toBeGreaterThan(view.indexOf('"text":"A"'))
  expect(JSON.stringify(good(doc.thumbnail({ page: 2, size: 160 })).drawing.instructions)).toContain('DRAFT')
  const changed: Writer = good(doc.edit('editor', shelfContext()))
  expect(changed.watermark({ ...back, asset: null })).toBe(1)
  const next = good(changed.save())
  expect(Buffer.from(next).includes('DRAFT')).toBe(false)
  expect(Buffer.from(next).includes('REVIEW')).toBe(true)
  expect(good(good(openPdf(next, face)).search({ query: 'AB' }))).toEqual(initial)
  expect(changed.undo()).toBe(2)
  expect(good(changed.save())).toEqual(both)
  expect(changed.redo()).toBe(3)
  expect(good(changed.save())).toEqual(next)
  expect(draft.undo()).toBe(3)
  expect(good(draft.save())).toEqual(lower)
  expect(draft.undo()).toBe(4)
  expect(good(draft.save())).toEqual(original)
})
