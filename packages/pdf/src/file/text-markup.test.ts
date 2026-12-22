import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, pdfCommands, type PdfDraft } from '../public.ts'
import { cropped } from './text-bounds.cases.ts'
import { pageBytes } from './physical-page.cases.ts'

const fonts = await loadFonts(
  (name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)),
  ['Liberation Mono'],
)
const face = fonts.face({ family: 'Liberation Mono', bold: false, italic: false })
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
const read = (bytes: Uint8Array) => done(openPdf(bytes, face))
const style = { color: '#167F45', thickness: 1 }
interface Selection {
  readonly page: number
  readonly quads: readonly (readonly number[])[]
  readonly revision: number
}
interface Editable extends PdfDraft {
  readonly highlight: (input: Selection & { readonly color: string }) => number | Refusal
  readonly underline: (input: Selection & { readonly style: typeof style }) => number | Refusal
  readonly strike: (input: Selection & { readonly style: typeof style }) => number | Refusal
}
function marks(reader: { readonly markup: () => readonly unknown[] }) {
  return reader.markup()
}
function trial(bytes: Uint8Array, query: string) {
  const reader = read(bytes)
  const hit = done(reader.search({ query }))[0]
  if (!hit) throw Error('Missing trial text')
  const { page, quads } = hit
  const draft: Editable = done(reader.edit('editor', shelfContext()))
  return { draft, selection: { revision: 0, page, quads } }
}
function registered(name: string) {
  expect(pdfCommands.find((item) => item.name === name)).toBeDefined()
}

it('L09 saves a reversible translucent PDF highlight across a soft wrap and rejects forged and detached quads [cap:PD-29] [cap:CMD-PDF-HIGHLIGHT]', () => {
  registered('highlight')
  const bytes = cropped('wrapped')
  const { draft, selection } = trial(bytes, 'Alpha')
  const input = { ...selection, color: '#FFFF00' }
  expect(draft.highlight({ ...input, color: 'gold' })).toHaveProperty('refused', 'invalid')
  expect(draft.highlight({ ...input, quads: input.quads.slice().reverse() })).toHaveProperty('refused', 'invalid')
  expect(draft.highlight({ ...input, quads: input.quads.concat(input.quads) })).toHaveProperty('refused', 'invalid')
  expect(draft.highlight({ ...input, quads: [[12, 10, 18, 10, 18, 19, 12, 19]] })).toHaveProperty('refused', 'invalid')
  expect(draft.save()).toEqual(bytes)
  expect(draft.highlight(input)).toBe(1)
  expect(draft.highlight(input)).toBe(1)
  expect(draft.highlight({ ...input, color: '#123456' })).toHaveProperty('refused', 'changed_since')
  const saved = done(draft.save())
  const raw = Buffer.from(saved).toString('latin1')
  expect(raw).toContain('/Subtype /Highlight')
  expect(raw).toContain('/Subtype /Form')
  expect(raw).toContain('/ca 0.35')
  expect(raw).toContain('/QuadPoints [22 80 28 80 22 70 28 70')
  const reopened = read(saved)
  expect(marks(reopened)).toMatchObject([{ kind: 'highlight', page: 1, color: '#FFFF00', quads: input.quads }])
  expect(done(reopened.search({ query: 'Alpha' }))).toEqual(done(read(bytes).search({ query: 'Alpha' })))
  expect(JSON.stringify(done(reopened.render({ page: 1 })).drawing)).toContain('"opacity":0.35')
  const altered = Buffer.from(raw.replace('/ca 0.35', '/ca 0.25'), 'latin1')
  expect(openPdf(altered)).toHaveProperty('refused', 'invalid')
  expect(draft.setTextBox({ id: 'p_3g0R', revision: 1, text: 'Gamma\nBeta' })).toHaveProperty('refused', 'unsupported')
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(bytes)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})
it('L09 underlines a rotated PDF page at its baseline, keeps an existing link and prints the marked page [cap:PD-30] [cap:CMD-PDF-UNDERLINE]', () => {
  registered('underline')
  const bytes = pageBytes(2, true, false, true)
  const { draft, selection } = trial(bytes, 'AB')
  const input = { ...selection, style }
  expect(draft.underline({ ...input, page: 3 })).toHaveProperty('refused', 'deleted')
  expect(draft.underline({ ...input, style: { ...style, thickness: 0 } })).toHaveProperty('refused', 'invalid')
  expect(draft.underline(input)).toBe(1)
  const saved = done(draft.save()),
    raw = Buffer.from(saved).toString('latin1')
  expect(raw).toContain('/Subtype /Underline')
  expect(raw).toContain('/QuadPoints [30 48 36 48 30 38 36 38 36 48 41 48 36 38 41 38]')
  const reopened = read(saved)
  expect(reopened.links()).toEqual(read(bytes).links())
  expect(marks(reopened)).toMatchObject([{ kind: 'underline', page: 1, quads: selection.quads, ...style }])
  expect(JSON.stringify(done(reopened.render({ page: 1, intent: 'print' })).drawing)).toContain(style.color)
  expect(JSON.stringify(done(reopened.thumbnail({ page: 1, size: 100 })).drawing)).toContain(style.color)
  const another = done(reopened.edit('editor', shelfContext()))
  expect(
    another.setPdfLink({
      revision: 0,
      page: 1,
      region: { left: 10, bottom: 20, right: 20, top: 28 },
      destination: { kind: 'page', page: 2 },
    }),
  ).toBe(1)
  const linked = read(done(another.save()))
  expect(marks(linked)).toEqual(marks(reopened))
  expect(linked.links()).toHaveLength(2)
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(bytes)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})
it('L09 strikes through adjacent PDF text spans at their midlines without changing the original operators [cap:PD-31] [cap:CMD-PDF-STRIKE]', () => {
  registered('strike')
  const bytes = pageBytes(1, true, false, false)
  const { draft, selection } = trial(bytes, 'AB')
  const input = { ...selection, style: { ...style, thickness: 0.75 } }
  expect(draft.strike({ ...input, quads: [] })).toHaveProperty('refused', 'invalid')
  expect(draft.strike({ ...input, style: { ...style, thickness: 5 } })).toHaveProperty('refused', 'invalid')
  expect(draft.strike(input)).toBe(1)
  const saved = done(draft.save()),
    raw = Buffer.from(saved).toString('latin1')
  expect(raw).toContain('/Subtype /StrikeOut')
  expect(raw).toContain('(A) Tj (B) Tj')
  expect(raw).toContain('30 43 m 36 43 l')
  const restored = read(saved)
  expect(marks(restored)).toMatchObject([{ kind: 'strike', quads: selection.quads, ...input.style }])
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(bytes)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})
