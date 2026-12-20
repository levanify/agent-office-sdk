import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { scanBytes } from './insert-image.cases.ts'
import { plan } from './positioned-text.cases.ts'
import { physicalPage } from './physical-page.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const box = { x: 10, y: 12, width: 24, height: 32 }
const insert = { id: 'i_A', page: 1, asset: 'privateScan', box, revision: 0 }
const context = (bytes = scanBytes()) => ({ ...shelfContext(), upload: (id: string) => id === insert.asset ? bytes : undefined })

it('L09 refuses missing PDF image uploads and placements without throwing or changing the file [cap:PD-14] [cap:PD-15]', () => {
  const bytes = plan(), reader = done(openPdf(bytes)), editor = done(reader.edit('editor', shelfContext()))
  expect(reader.edit('viewer', context())).toHaveProperty('refused', 'not_allowed')
  expect(() => editor.insertImage(insert)).not.toThrow()
  expect(editor.insertImage(insert)).toHaveProperty('refused')
  expect(editor.setImageBounds({ revision: 0, id: insert.id, box })).toHaveProperty('refused', 'deleted')
  expect(editor.save()).toEqual(bytes)
  expect(editor.history()).toEqual({ revision: 0, undo: null, redo: null })
})
it('L09 reuses one uploaded JPEG on two PDF pages without persisting the upload handle [cap:PD-14]', () => {
  const original = plan(), reader = done(openPdf(original)), upload = scanBytes()
  const editor = done(reader.edit('editor', context(upload))), other = done(reader.edit('editor', context()))
  expect(editor.insertImage(insert)).toBe(1)
  expect(editor.insertImage(insert)).toBe(1)
  expect(editor.insertImage({ ...insert, id: 'i_B', page: 2, revision: 1 })).toBe(2)
  upload.fill(0)
  const saved = done(editor.save()), copy = done(openPdf(saved))
  const raw = Buffer.from(saved).toString('latin1')
  expect(raw).not.toContain(insert.asset)
  expect(raw.match(/\/Subtype \/Image\b/g)).toHaveLength(1)
  expect(raw).toContain('/Width 12 /Height 16')
  expect(copy.images()).toEqual([
    { id: 'i_A', page: 1, box, pixels: { width: 12, height: 16 } },
    { id: 'i_B', page: 2, box, pixels: { width: 12, height: 16 } },
  ])
  const view = done(copy.render({ page: 1 })), printed = done(copy.render({ page: 2, intent: 'print' }))
  expect([...view.media.keys()]).toEqual([...printed.media.keys()])
  expect(Buffer.from([...view.media.values()][0]?.bytes ?? [])).toEqual(scanBytes())
  expect(done(copy.thumbnail({ page: 1, size: 100 })).media.size).toBe(1)
  expect(editor.undo()).toBe(3)
  expect(editor.undo()).toBe(4)
  expect(editor.save()).toEqual(original)
  expect(editor.redo()).toBe(5)
  expect(editor.redo()).toBe(6)
  expect(editor.save()).toEqual(saved)
  expect(other.save()).toEqual(original)
  expect(reader.images()).toEqual([])
})
it('L09 moves only one of two shared PDF image placements after reopening and without a new upload [cap:PD-14] [cap:PD-15]', () => {
  const draft = done(done(openPdf(plan())).edit('editor', context()))
  expect(draft.insertImage(insert)).toBe(1)
  const second = { x: 50, y: 20, width: 24, height: 32 }
  expect(draft.insertImage({ ...insert, id: 'i_B', revision: 1, box: second })).toBe(2)
  const saved = done(draft.save()), doc = done(openPdf(saved))
  const editor = done(doc.edit('editor', shelfContext())), other = done(doc.edit('editor', shelfContext()))
  const moved = { x: 164, y: 52, width: 36, height: 48 }
  const change = { revision: 0, id: 'i_A', box: moved }
  expect(editor.setImageBounds(change)).toBe(1)
  expect(editor.setImageBounds(change)).toBe(1)
  expect(editor.setImageBounds({ ...change, box })).toHaveProperty('refused', 'changed_since')
  const modified = done(editor.save()), copy = done(openPdf(modified))
  expect(copy.images().map((image) => image.box)).toEqual([moved, second])
  const raw = Buffer.from(modified).toString('latin1')
  expect(raw).toContain('q 36 0 0 48 164 0 cm /i_A Do Q')
  expect(raw).toContain('q 24 0 0 32 50 48 cm /i_B Do Q')
  expect(raw.match(/\/Subtype \/Image\b/g)).toHaveLength(1)
  expect(done(copy.render({ page: 1 })).media.size).toBe(1)
  expect(editor.undo()).toBe(2)
  expect(editor.save()).toEqual(saved)
  expect(editor.setImageBounds({ ...change, revision: 2, box: { ...moved, x: 165 } })).toHaveProperty('refused')
  expect(editor.setImageBounds({ ...change, revision: 2, box: { ...moved, height: 0 } })).toHaveProperty('refused')
  expect(editor.redo()).toBe(3)
  expect(editor.save()).toEqual(modified)
  expect(other.save()).toEqual(saved)
})
it('L09 refuses incomplete scans, conflicting PDF image IDs and destructive mixing with existing text [cap:PD-14]', () => {
  const reader = done(openPdf(plan()))
  for (const bad of [Buffer.from('not an image'), scanBytes().subarray(0, -2), Buffer.concat([scanBytes().subarray(0, -50), Buffer.from([255, 217])])]) {
    expect(done(reader.edit('editor', context(bad))).insertImage(insert)).toHaveProperty('refused')
  }
  const editor = done(reader.edit('editor', context()))
  expect(editor.insertImage(insert)).toBe(1)
  expect(editor.insertImage({ ...insert, revision: 1, page: 2 })).toHaveProperty('refused')
  expect(editor.setTextBox({ revision: 1, page: 1, box, size: 10, text: 'Text' })).toHaveProperty('refused')
  expect(editor.setTextBox({ revision: 1, page: 2, box, size: 10, text: 'Text' })).toBe(2)
  expect(editor.insertImage({ ...insert, id: 'i_B', revision: 2, page: 2 })).toHaveProperty('refused')
  const reopened = done(openPdf(done(editor.save())))
  expect(reopened.images()).toHaveLength(1)
  expect(reopened.textBoxes()).toHaveLength(1)
  expect(done(done(physicalPage(1)).edit('editor', context())).insertImage(insert)).toHaveProperty('refused')
})
