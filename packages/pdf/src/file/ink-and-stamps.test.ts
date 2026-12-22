import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, pdfCommands, type PdfDraft, type PdfReader } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
const fonts = await loadFonts(
  (name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)),
  ['Liberation Mono'],
)
const face = fonts.face({ family: 'Liberation Mono', bold: false, italic: false })
const bytes = pageBytes(2, true, false, true)
interface Reader extends PdfReader {
  readonly annotations: () => readonly unknown[]
}
interface Draft extends PdfDraft {
  readonly ink: (input: typeof drawing & { readonly id?: string }) => number | Refusal
  readonly stamp: (
    input: Omit<typeof seal, 'template'> & { readonly id?: string; readonly template: 'PAID' | 'RECEIVED' },
  ) => number | Refusal
}
const read = (raw: Uint8Array): Reader => done(openPdf(raw, face))
const edit = (raw: Uint8Array): Draft => done(read(raw).edit('editor', shelfContext()))
const base = { page: 1, revision: 0 }
const points = [
  { x: 10, y: 20, pressure: 0 },
  { x: 20, y: 40, pressure: 0.5 },
  { x: 30, y: 26, pressure: 1 },
]
const stroke = { width: 4, color: '#1647B4' }
const drawing = { ...base, paths: [points], stroke }
const seal = {
  ...base,
  template: 'RECEIVED' as const,
  date: '2024-02-29',
  box: { x: 10, y: 80, width: 72, height: 30 },
}
const raw = (data: Uint8Array) => Buffer.from(data).toString('latin1')
it('L09 draws variable width PDF ink, restores all samples and revises the same path after reopening [cap:PD-32] [cap:CMD-PDF-INK]', () => {
  expect(pdfCommands.find((item) => item.name === 'ink')).toBeDefined()
  const draft = edit(bytes)
  for (const paths of [
    [],
    [points.slice(1, 2)],
    [points.map(() => ({ x: 10, y: 10, pressure: 1 }))],
    [points.map((p) => ({ ...p, pressure: -1 }))],
    [points.map((p) => ({ ...p, x: 99 }))],
    Array.from({ length: 17 }, () => points),
    Array.from({ length: 5 }, () => Array.from({ length: 150 }, () => points).flat()),
  ])
    expect(draft.ink({ ...drawing, paths })).toHaveProperty('refused', 'invalid')
  expect(draft.ink({ ...drawing, id: 'a_3' })).toHaveProperty('refused', 'deleted')
  expect(draft.save()).toEqual(bytes)
  expect(draft.ink(drawing)).toBe(1)
  expect(draft.ink(drawing)).toBe(1)
  expect(draft.ink({ ...drawing, paths: [points.slice(1)] })).toHaveProperty('refused', 'changed_since')
  const saved = done(draft.save())
  expect(raw(saved)).toContain('/Subtype /Ink')
  expect(raw(saved)).toContain('/InkList [[20 25 30 30 23 35]]')
  expect(raw(saved)).toContain('0.5 w')
  expect(raw(saved)).toContain('1.5 w')
  const reopened = read(saved)
  expect(reopened.annotations()).toEqual([{ id: 'a_1', kind: 'ink', page: 1, paths: [points], stroke }])
  expect(reopened.links()).toEqual(read(bytes).links())
  expect(JSON.stringify(done(reopened.render({ page: 1, intent: 'print' })).drawing)).toContain(stroke.color)
  const second = edit(saved)
  expect(second.ink({ ...drawing, id: 'a_1', paths: [points.slice(1), points] })).toBe(1)
  const changed = read(done(second.save()))
  expect(changed.annotations()).toEqual([{ id: 'a_1', kind: 'ink', page: 1, paths: [points.slice(1), points], stroke }])
  expect(second.undo()).toBe(2)
  expect(second.save()).toEqual(saved)
  expect(second.redo()).toBe(3)
  expect(read(done(second.save())).annotations()).toEqual(changed.annotations())
  expect(openPdf(Buffer.from(raw(saved).replace('0.5 w', '0.9 w'), 'latin1'))).toHaveProperty('refused', 'invalid')
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(bytes)
})
it('L09 places a dated visual stamp on a cropped rotated PDF beside editable ink and a link without signing [cap:PD-33] [cap:CMD-PDF-STAMP]', () => {
  expect(pdfCommands.find((item) => item.name === 'stamp')).toBeDefined()
  const draft = edit(bytes)
  expect(draft.stamp({ ...seal, date: '2023-02-29' })).toHaveProperty('refused', 'invalid')
  expect(draft.stamp({ ...seal, box: { ...seal.box, width: 91 } })).toHaveProperty('refused', 'invalid')
  expect(draft.stamp({ ...seal, page: 3 })).toHaveProperty('refused', 'deleted')
  expect(draft.stamp(seal)).toBe(1)
  expect(draft.stamp(seal)).toBe(1)
  expect(draft.ink({ ...drawing, revision: 1, id: 'a_1' })).toHaveProperty('refused', 'invalid')
  expect(draft.ink({ ...drawing, revision: 1 })).toBe(2)
  const saved = done(draft.save())
  expect(raw(saved)).toContain('/Subtype /Stamp')
  expect(raw(saved)).toContain('/Rect [50 25 65 61]')
  expect(raw(saved)).toContain('/Contents (RECEIVED 2024-02-29)')
  expect(raw(saved)).not.toContain('/Sig')
  expect(raw(saved)).not.toContain('/AcroForm')
  const reopened = read(saved)
  const stamp = {
    id: 'a_1',
    page: 1,
    kind: 'stamp',
    template: 'RECEIVED',
    date: seal.date,
    box: seal.box,
    verified: false,
  }
  expect(reopened.annotations()).toEqual([stamp, { id: 'a_2', kind: 'ink', page: 1, paths: [points], stroke }])
  expect(reopened.links()).toEqual(read(bytes).links())
  const thumb = (data: Uint8Array) => done(read(data).thumbnail({ page: 1, size: 100 })).drawing
  const another = edit(saved)
  expect(another.stamp({ ...seal, id: 'a_1', template: 'PAID', box: { ...seal.box, y: 130 } })).toBe(1)
  const revised = done(another.save())
  expect(read(revised).annotations()[0]).toEqual({ ...stamp, template: 'PAID', box: { ...seal.box, y: 130 } })
  expect(thumb(revised)).not.toEqual(thumb(saved))
  expect(another.undo()).toBe(2)
  expect(another.save()).toEqual(saved)
  expect(another.redo()).toBe(3)
  expect(another.save()).toEqual(revised)
  expect(openPdf(Buffer.from(raw(saved).replace('2024-02-29', '2024-02-28'), 'latin1'))).toHaveProperty(
    'refused',
    'invalid',
  )
})
