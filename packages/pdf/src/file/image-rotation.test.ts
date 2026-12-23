import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, pdf, type PdfDraft, type Rendition } from '../public.ts'
import { scanBytes } from './insert-image.cases.ts'
import { plan } from './positioned-text.cases.ts'

interface Editable extends PdfDraft {
  readonly imageRotation: (request: {
    readonly object: string
    readonly angle: number
    readonly origin: 'center'
    readonly revision: number
  }) => number | Refusal
}
interface Displayed extends Rendition {
  readonly images: readonly { readonly id: string; readonly angle: number; readonly matrix: readonly number[] }[]
  readonly imageAt: (x: number, y: number) => string | undefined
}
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
const box = { x: 40, y: 30, width: 60, height: 20 }
const turn = { object: 'i_A', angle: 90, origin: 'center', revision: 0 } as const
function original() {
  const reader = done(openPdf(plan()))
  const draft = done(reader.edit('editor', { ...shelfContext(), upload: scanBytes }))
  const first = { id: 'i_A', asset: 'private', page: 1, box, revision: 0 }
  expect(draft.insertImage(first)).toBe(1)
  expect(draft.insertImage({ ...first, id: 'i_B', box: { ...box, x: 120, y: 0 }, revision: 1 })).toBe(2)
  return done(draft.save())
}

it('L09 turns only the selected PDF placement and preserves its center and JPEG across reopen, undo and redo [cap:PD-16] [cap:CMD-PDF-IMAGE-ROTATION]', () => {
  const bytes = original(),
    doc = done(openPdf(bytes))
  const draft: Editable = done(doc.edit('editor', shelfContext()))
  expect(pdf.edits.map((entry) => entry.name)).toContain('imageRotation')
  expect(draft.imageRotation(turn)).toBe(1)
  expect(draft.imageRotation(turn)).toBe(1)
  expect(draft.imageRotation({ ...turn, angle: -90 })).toHaveProperty('refused', 'changed_since')
  const saved = done(draft.save())
  const raw = Buffer.from(saved).toString('latin1')
  expect(raw).toContain('q 0 -60 20 0 60 90 cm /i_A Do Q')
  expect(raw).toContain('q 60 0 0 20 120 80 cm /i_B Do Q')
  expect(raw.match(/\/Subtype \/Image\b/g)).toHaveLength(1)
  const reopened = done(openPdf(saved))
  expect(reopened.images()[0]).toMatchObject({ id: 'i_A', box, angle: 90 })
  expect(reopened.images()[1]).toEqual(doc.images()[1])
  const page: Displayed = done(reopened.render({ page: 1 }))
  expect(page.images[0]).toEqual({ id: 'i_A', angle: 90, matrix: [0, 60, -20, 0, 80, 10] })
  expect(Buffer.from([...page.media.values()][0]?.bytes ?? [])).toEqual(scanBytes())
  expect(page.imageAt(70, 15)).toBe('i_A')
  expect(page.imageAt(50, 35)).toBeUndefined()
  const crop: Displayed = done(reopened.render({ page: 1, scale: 2, region: { x: 20, y: 5, width: 90, height: 70 } }))
  expect(crop.imageAt(100, 20)).toBe('i_A')
  expect(crop.imageAt(60, 60)).toBeUndefined()
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(bytes)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})

it('L09 validates PDF angle, target, crop and corner hits without mutating refused placements [cap:PD-16] [cap:CMD-PDF-IMAGE-ROTATION]', () => {
  const bytes = original(),
    doc = done(openPdf(bytes))
  expect(doc.edit('viewer', shelfContext())).toHaveProperty('refused', 'not_allowed')
  const draft: Editable = done(doc.edit('editor', shelfContext()))
  expect(draft).toHaveProperty('imageRotation')
  for (const angle of [361, -361, Number.NaN, Infinity])
    expect(draft.imageRotation({ ...turn, angle })).toHaveProperty('refused', 'invalid')
  expect(draft.imageRotation({ ...turn, object: 'i_C' })).toHaveProperty('refused', 'deleted')
  expect(draft.imageRotation({ ...turn, object: 'i_B' })).toHaveProperty('refused', 'invalid')
  expect(draft.imageRotation({ ...turn, angle: 360 })).toBe(0)
  expect(draft.save()).toEqual(bytes)
  expect(draft.history()).toEqual({ revision: 0, undo: null, redo: null })
  expect(draft.imageRotation({ ...turn, angle: -45.25 })).toBe(1)
  const saved = done(draft.save())
  expect(draft.setImageBounds({ revision: 1, id: 'i_A', box: { ...box, y: 0 } })).toHaveProperty('refused', 'invalid')
  const reopened = done(openPdf(saved))
  const page: Displayed = done(reopened.render({ page: 1 }))
  expect(page.imageAt(70, 40)).toBe('i_A')
  expect(page.imageAt(53, 57)).toBe('i_A')
  expect(page.imageAt(53, 23)).toBeUndefined()
  expect(page.images[0]?.angle).toBe(314.75)
  const spoof = Buffer.from(saved).toString('latin1').replace('314.75]', '315.75]')
  expect(openPdf(Buffer.from(spoof, 'latin1'))).toHaveProperty('refused', 'invalid')
  expect(draft.save()).toEqual(saved)
})
