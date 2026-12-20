import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, pageAsSvg, shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { plan } from './positioned-text.cases.ts'

const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)), ['Liberation Mono'])
const regular = fonts.face({ family: 'Liberation Mono', bold: false, italic: false })
const bold = fonts.face({ family: 'Liberation Mono', bold: true, italic: false })
const red = { start: 1, end: 4, font: 'Courier', weight: 'bold', color: '#ff0000' } as const
const request = { revision: 0, id: 'p_4g0R', ...red }
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('L09 refuses a bold substitute for a regular PDF story so the weight cannot change silently [cap:PD-09]', () => {
  const pdf = done(openPdf(plan('written'), bold))
  expect(pdf.render({ page: 2 })).toHaveProperty('refused', 'unsupported')
  expect(pdf.thumbnail({ page: 2, size: 100 })).toHaveProperty('refused', 'unsupported')
  expect(done(pdf.search({ query: 'Alpha' }))).toHaveLength(1)
})
it('L09 saves a red bold middle range without moving glyphs and reports both substitute faces [cap:PD-09]', () => {
  const bytes = plan('written'), reader = done(openPdf(bytes)), editor = done(reader.edit('editor', shelfContext()))
  const other = done(reader.edit('editor', shelfContext()))
  expect(editor.setTextStyle(request)).toBe(1)
  expect(editor.setTextStyle(request)).toBe(1)
  expect(editor.setTextStyle({ ...request, color: '#0000ff' })).toHaveProperty('refused', 'changed_since')
  const saved = done(editor.save()), reopened = done(openPdf(saved, regular, bold))
  expect(reopened.textBoxes()[0]?.styles).toEqual([red])
  expect(reopened.search({ query: 'Alpha' })).toEqual(reader.search({ query: 'Alpha' }))
  expect(reopened.search({ query: 'Beta' })).toEqual(reader.search({ query: 'Beta' }))
  expect(done(openPdf(saved, regular)).render({ page: 2 })).toHaveProperty('refused', 'unsupported')
  const { drawing } = done(reopened.render({ page: 2 }))
  expect(drawing.notExact).toHaveLength(2)
  expect(drawing.notExact.join(' ')).toContain('Liberation Mono Bold')
  expect(pageAsSvg(drawing, fonts, () => undefined)).toContain('#ff0000')
  expect(JSON.stringify(drawing.instructions)).toContain('"text":"lph"')
  expect(done(reopened.thumbnail({ page: 2, size: 100 })).drawing.notExact).toEqual(drawing.notExact)
  expect(editor.undo()).toBe(2)
  expect(editor.save()).toEqual(bytes)
  expect(editor.redo()).toBe(3)
  expect(editor.save()).toEqual(saved)
  expect(other.save()).toEqual(bytes)
})
it('L09 splits a styled range on overwrite and coalesces adjacent equal glyphs after reopening [cap:PD-09]', () => {
  const first = done(done(openPdf(plan('written'))).edit('editor', shelfContext()))
  expect(first.setTextStyle(request)).toBe(1)
  const draft = done(done(openPdf(done(first.save()))).edit('editor', shelfContext()))
  expect(draft.setTextStyle({ ...request, start: 2, end: 3, weight: 'normal', color: '#0033cc' })).toBe(1)
  const expected = [{ ...red, end: 2 }, { ...red, start: 2, end: 3, weight: 'normal', color: '#0033cc' }, { ...red, start: 3 }]
  expect(done(openPdf(done(draft.save()))).textBoxes()[0]?.styles).toEqual(expected)
  expect(draft.setTextStyle({ ...request, revision: 1, start: 2, end: 5 })).toBe(2)
  expect(draft.textBoxes()[0]?.styles).toEqual([{ ...red, end: 5 }])
  expect(draft.setTextBox({ revision: 2, id: request.id, text: 'Reset' })).toHaveProperty('refused')
  expect(draft.setTextStyle({ ...request, revision: 2, start: 0, end: 5, weight: 'normal', color: '#000000' })).toBe(3)
  expect(draft.setTextBox({ revision: 3, id: request.id, text: 'Reset' })).toBe(4)
  expect(done(openPdf(done(draft.save()))).search({ query: 'Alpha' })).toEqual([])
})
it('L09 refuses broken selections and unknown fonts without losing the pending PDF redo [cap:PD-09]', () => {
  const bytes = plan('written'), draft = done(done(openPdf(bytes)).edit('editor', shelfContext()))
  expect(draft.setTextStyle(request)).toBe(1)
  expect(draft.undo()).toBe(2)
  for (const change of [{ start: -1 }, { end: 1 }, { end: 6 }, { end: 11 }, { color: '#12345Z' }, { id: 'p_3g0R' }, { font: 'Unavailable' }]) {
    expect(draft.setTextStyle({ ...request, revision: 2, ...change })).toHaveProperty('refused')
    expect(draft.save()).toEqual(bytes)
  }
  expect(draft.redo()).toBe(3)
  expect(draft.textBoxes()[0]?.styles).toEqual([red])
})
