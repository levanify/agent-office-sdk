import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, openPdfSource, pdfCommands, pdf } from '../public.ts'
import { scanBytes } from './insert-image.cases.ts'
import { plan } from './positioned-text.cases.ts'
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
function command(name: string) {
  const definition = pdfCommands.find((item) => item.name === name)
  expect(definition).toBeDefined()
  if (definition === undefined) throw Error('Command missing')
  expect(pdf.edits.find((item) => item.name === name)).toBe(definition)
  return definition
}
const box = { x: 2, y: 4, width: 24, height: 32 }
const input = { page: 1, id: 'i_A', asset: 'privateJPEG', box }
const context = { ...shelfContext(), upload: (id: string) => (id === input.asset ? scanBytes() : undefined) }

it('L09 reopens a registered PDF insertion, reverses its only JPEG and restores the same placement [cap:PD-14] [cap:CMD-PDF-INSERT-IMAGE]', () => {
  const edit = command('insertImage')
  const source = done(openPdfSource(plan()))
  expect(edit.prepare(source, { ...input, asset: 'unknown' }, context)).toHaveProperty('refused', 'deleted')
  expect(edit.prepare(source, { ...input, box: { ...box, x: -1 } }, context)).toHaveProperty('refused', 'invalid')
  const take = done(done(edit.prepare(source, input, context)).run(source))
  const bytes = Buffer.from(source.copy())
  expect(bytes.includes(scanBytes())).toBe(true)
  expect(bytes.includes(input.asset)).toBe(false)
  expect(done(openPdf(bytes)).images()).toEqual([{ page: 1, id: 'i_A', box, pixels: { width: 12, height: 16 } }])
  const reopened = done(openPdfSource(bytes))
  const redo = done(done(edit.confirm(reopened, take.recorded)).run(reopened))
  const clean = Buffer.from(reopened.copy())
  expect(clean.includes(scanBytes())).toBe(false)
  expect(clean.includes('/AOImages')).toBe(false)
  expect(done(openPdf(clean)).images()).toEqual([])
  done(done(edit.confirm(reopened, redo.recorded)).run(reopened))
  expect(done(openPdf(reopened.copy())).images()).toEqual(done(openPdf(bytes)).images())
})
it('L09 scales just one registered PDF image on a shared asset and checks transformed corners [cap:PD-15] [cap:CMD-PDF-SET-IMAGE-BOUNDS]', () => {
  const resize = command('setImageBounds')
  const draft = done(done(openPdf(plan())).edit('editor', context))
  expect(draft.insertImage({ ...input, revision: 0, box: { ...box, x: 10 } })).toBe(1)
  expect(draft.insertImage({ ...input, id: 'i_B', revision: 1, page: 2 })).toBe(2)
  expect(draft.imageRotation({ revision: 2, object: 'i_A', angle: 90, origin: 'center' })).toBe(3)
  const source = done(openPdfSource(done(draft.save())))
  const before = source.reader.images()
  const move = { id: 'i_A', box: { x: 66, y: 14, width: 36, height: 48 } }
  expect(resize.prepare(source, { ...move, box: { ...move.box, x: 0 } }, context)).toHaveProperty('refused', 'invalid')
  const restore = done(done(resize.prepare(source, move, context)).run(source))
  const bytes = Buffer.from(source.copy())
  expect(bytes.toString('latin1').match(/\/Subtype \/Image\b/g)).toHaveLength(1)
  expect(done(openPdf(bytes)).images()).toEqual([{ ...before[0], box: move.box }, before[1]])
  done(done(resize.confirm(source, restore.recorded)).run(source))
  expect(done(openPdf(source.copy())).images()).toEqual(before)
})
