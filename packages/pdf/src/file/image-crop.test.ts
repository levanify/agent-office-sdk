import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, pdf, pdfCommands, type PdfDraft } from '../public.ts'
import { scanBytes } from './insert-image.cases.ts'
import { plan } from './positioned-text.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
const clip = { x: 3, y: 4, width: 6, height: 8 }
const crop = { object: 'i_C', clip, revision: 0 }
const front = { objects: ['i_C', 'i_A'], position: 'front', revision: 0 } as const
interface Editable extends PdfDraft {
  readonly imageCrop: (input: {
    readonly object: string
    readonly clip: typeof clip | null
    readonly revision: number
  }) => number | Refusal
  readonly imageOrder: (input: {
    readonly objects: readonly string[]
    readonly position: 'front' | 'back'
    readonly revision: number
  }) => number | Refusal
}
function pictures() {
  const draft = done(done(openPdf(plan())).edit('editor', { ...shelfContext(), upload: scanBytes }))
  for (const [revision, id] of ['i_A', 'i_B', 'i_C', 'i_D'].entries())
    expect(
      draft.insertImage({
        id,
        asset: 'trial',
        page: id === 'i_D' ? 2 : 1,
        box: { x: 40, y: 30, width: 60, height: 20 },
        revision,
      }),
    ).toBe(revision + 1)
  const bytes = done(draft.save())
  const edit: Editable = done(done(openPdf(bytes)).edit('editor', shelfContext()))
  return { bytes, edit }
}
function registered(name: string) {
  const command = pdfCommands.find((item) => item.name === name)
  expect(command).toBeDefined()
  expect(pdf.edits.find((item) => item.name === name)).toBe(command)
}
it('L09 crops only a chosen PDF image and restores its full data across undo, zoom, rotation and print [cap:PD-17] [cap:CMD-PDF-IMAGE-CROP]', () => {
  registered('imageCrop')
  const { edit, bytes } = pictures()
  for (const invalid of [
    { ...clip, x: -1 },
    { ...clip, width: 0 },
    { ...clip, height: 13 },
    { ...clip, width: 9.5 },
    { ...clip, x: 7 },
  ]) {
    expect(edit.imageCrop({ ...crop, clip: invalid })).toHaveProperty('refused', 'invalid')
  }
  expect(edit.imageCrop({ ...crop, object: 'i_G' })).toHaveProperty('refused', 'deleted')
  expect(edit.save()).toEqual(bytes)
  expect(edit.imageCrop(crop)).toBe(1)
  expect(edit.imageCrop(crop)).toBe(1)
  expect(edit.imageCrop({ ...crop, clip: null })).toHaveProperty('refused', 'changed_since')
  const saved = done(edit.save())
  const raw = Buffer.from(saved).toString('latin1')
  expect(raw).toContain('cm 0.25 0.25 0.5 0.5 re W n /i_C Do Q')
  expect(raw.match(/\/Subtype \/Image\b/g)).toHaveLength(1)
  expect(Buffer.from(saved).includes(scanBytes())).toBe(true)
  const reopened = done(openPdf(saved))
  expect(reopened.images()[2]).toMatchObject({ id: 'i_C', clip })
  for (const picture of [
    done(reopened.render({ page: 1 })),
    done(reopened.render({ page: 1, intent: 'print' })),
    done(reopened.thumbnail({ page: 1, size: 200 })),
  ]) {
    expect(picture.imageAt(70, 40)).toBe('i_C')
    expect(picture.imageAt(50, 40)).toBe('i_B')
    expect(picture.imageAt(70, 48)).toBe('i_B')
    expect(JSON.stringify(picture.drawing.instructions).match(/"kind":"clip"/g)).toHaveLength(2)
  }
  const changed = raw.replace('0.25 0.25 0.5', '0.75 0.25 0.5')
  expect(openPdf(Buffer.from(changed, 'latin1'))).toHaveProperty('refused', 'invalid')
  expect(edit.undo()).toBe(2)
  expect(edit.save()).toEqual(bytes)
  expect(edit.redo()).toBe(3)
  expect(edit.save()).toEqual(saved)
  expect(edit.imageRotation({ object: 'i_C', angle: 90, origin: 'center', revision: 3 })).toBe(4)
  const turned = done(
    done(openPdf(done(edit.save()))).render({ page: 1, scale: 2, region: { x: 20, y: 5, width: 90, height: 70 } }),
  )
  expect(turned.imageAt(100, 70)).toBe('i_C')
  expect(turned.imageAt(100, 20)).toBeUndefined()
  expect(edit.imageCrop({ ...crop, clip: null, revision: 4 })).toBe(5)
  expect(done(done(openPdf(done(edit.save()))).render({ page: 1 })).imageAt(70, 15)).toBe('i_C')
})
it('L09 reorders overlapping PDF picture groups in prior relative order and rejects mixed pages without changing paint [cap:PD-18] [cap:CMD-PDF-IMAGE-ORDER]', () => {
  registered('imageOrder')
  const { edit, bytes } = pictures()
  for (const objects of [[], ['i_A', 'i_A'], ['i_A', 'i_D']])
    expect(edit.imageOrder({ ...front, objects })).toHaveProperty('refused', 'invalid')
  expect(edit.imageOrder({ ...front, objects: ['i_F'] })).toHaveProperty('refused', 'deleted')
  expect(edit.save()).toEqual(bytes)
  expect(edit.imageOrder(front)).toBe(1)
  expect(edit.imageOrder(front)).toBe(1)
  expect(edit.imageOrder({ ...front, position: 'back' })).toHaveProperty('refused', 'changed_since')
  const saved = done(edit.save())
  expect(
    Buffer.from(saved)
      .toString('latin1')
      .match(/\/i_[A-Z] Do Q/g),
  ).toEqual(['/i_B Do Q', '/i_A Do Q', '/i_C Do Q', '/i_D Do Q'])
  expect(
    done(openPdf(saved))
      .images()
      .map((item) => item.id),
  ).toEqual(['i_B', 'i_A', 'i_C', 'i_D'])
  expect(edit.undo()).toBe(2)
  expect(edit.save()).toEqual(bytes)
  expect(edit.redo()).toBe(3)
  expect(edit.save()).toEqual(saved)
  expect(edit.imageOrder({ ...front, position: 'back', revision: 3 })).toBe(4)
  const back = done(openPdf(done(edit.save())))
  expect(done(back.render({ page: 1, intent: 'print' })).imageAt(70, 40)).toBe('i_B')
  expect(done(back.thumbnail({ page: 1, size: 200 })).imageAt(70, 40)).toBe('i_B')
})
