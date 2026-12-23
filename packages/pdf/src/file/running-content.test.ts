import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { plan } from './positioned-text.cases.ts'

const fonts = await loadFonts(
  (name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)),
  ['Liberation Mono'],
)
const face = fonts.face({ family: 'Liberation Mono', bold: false, italic: false })
function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
const request = {
  pages: ['4 0 R'],
  header: 'Study (A)',
  footer: '{page}',
  number: { start: 20, padding: 3 },
  revision: 0,
}
it('L09 keeps running text separate from editable stories and rejects altered generated streams [cap:PD-26] [cap:CMD-PDF-PAGE-FURNITURE]', () => {
  const original = plan('written')
  const before = good(openPdf(original, face))
  const writer = good(before.edit('editor', shelfContext()))
  expect(writer.pageFurniture(request)).toBe(1)
  const bytes = good(writer.save())
  const doc = good(openPdf(bytes, face))
  expect(doc.textBoxes()).toEqual(before.textBoxes())
  expect(good(doc.search({ query: 'Study' }))).toMatchObject([{ page: 2, text: 'Study' }])
  expect(good(doc.search({ query: '021' }))).toHaveLength(1)
  expect(good(doc.search({ query: '020' }))).toEqual([])
  const preview = good(doc.render({ page: 2 })).drawing
  expect(JSON.stringify(preview.instructions)).toContain('Study (A)')
  expect(JSON.stringify(good(doc.thumbnail({ page: 2, size: 180 })).drawing.instructions)).toContain('021')
  const alter = Buffer.from(bytes)
  const start = alter.indexOf('(021) Tj')
  expect(start).toBeGreaterThan(0)
  alter[start + 1] = 49
  expect(openPdf(alter, face)).toHaveProperty('refused')
  const next = good(doc.edit('editor', shelfContext()))
  expect(next.movePages({ ids: ['4 0 R'], before: '3 0 R', revision: 0 })).toBe(1)
  const reordered = good(openPdf(good(next.save()), face))
  expect(good(reordered.search({ query: '020' }))).toMatchObject([{ page: 1 }])
  expect(good(reordered.search({ query: '021' }))).toEqual([])
  const clear = good(reordered.edit('editor', shelfContext()))
  expect(clear.pageFurniture({ ...request, header: '', footer: '' })).toBe(1)
  const plain = good(clear.save())
  expect(Buffer.from(plain).includes('Study')).toBe(false)
  expect(good(openPdf(plain, face)).textBoxes()).toEqual(reordered.textBoxes())
})
