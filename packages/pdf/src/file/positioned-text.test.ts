import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, pageAsSvg, shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { plan } from './positioned-text.cases.ts'
import { physicalPage } from './physical-page.cases.ts'

const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)), ['Liberation Mono'])
const face = fonts.face({ family: 'Liberation Mono', bold: false, italic: false })
const box = { x: 12, y: 10, width: 30, height: 22 }
const insert = { revision: 0, page: 2, box, size: 10, text: 'A(B)C\nD\\E' }
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('L09 renders a positioned Courier story on the same baselines and advances used for selection [cap:PD-08]', () => {
  const pdf = done(openPdf(plan('written'), face))
  const rendered = pdf.render({ page: 2 })
  expect(rendered).toMatchObject({ id: '4 0 R', drawing: { width: 200, height: 100 } })
  const { drawing } = done(rendered)
  expect(drawing.notExact.join(' ')).toContain('Liberation Mono')
  expect(JSON.stringify(drawing.instructions)).toContain('Alpha')
  expect(pageAsSvg(drawing, fonts, () => undefined)).toContain('<path')
  expect(done(pdf.thumbnail({ page: 2, size: 100 })).drawing.width).toBe(100)
  expect(pdf.textBoxes()).toEqual([{ id: 'p_4g0R', page: 2, box, size: 10, text: 'Alpha\nBeta', font: 'Courier', lines: [{ start: 0, baseline: 18, width: 30 }, { start: 6, baseline: 30, width: 24 }] }])
  expect(done(pdf.search({ query: 'Beta' }))[0]?.quads[0]).toEqual([12, 22, 18, 22, 18, 32, 12, 32])
  expect(done(openPdf(plan('written'))).render({ page: 2 })).toHaveProperty('refused', 'unsupported')
})
it('L09 inserts escaped text on a blank page and replaces it by durable ID after reopening with a bookmark [cap:PD-08]', () => {
  const bytes = plan(), pdf = done(openPdf(bytes))
  expect(pdf.edit('viewer', shelfContext())).toHaveProperty('refused', 'not_allowed')
  const draft = done(pdf.edit('editor', shelfContext())), other = done(pdf.edit('editor', shelfContext()))
  expect(draft.setTextBox(insert)).toBe(1)
  expect(draft.setTextBox(insert)).toBe(1)
  expect(draft.setTextBox({ ...insert, text: 'Other' })).toHaveProperty('refused')
  expect(draft.setBookmarks({ revision: 1, entries: [{ title: 'Part', depth: 0, page: 2 }] })).toBe(2)
  const saved = done(draft.save()), reopened = done(openPdf(saved, face))
  const story = reopened.textBoxes()[0]
  expect(story).toMatchObject({ id: 'p_4g0R', page: 2, box, size: 10, text: insert.text })
  if (story === undefined) throw new Error('Missing reopened text')
  expect(done(reopened.search({ query: 'A(B)C' }))[0]?.quads.at(-1)).toEqual([36, 10, 42, 10, 42, 20, 36, 20])
  expect(done(reopened.search({ query: 'D\\E' }))[0]?.page).toBe(2)
  expect(draft.undo()).toBe(3)
  expect(draft.undo()).toBe(4)
  expect(draft.save()).toEqual(bytes)
  expect(draft.redo()).toBe(5)
  expect(draft.redo()).toBe(6)
  expect(draft.save()).toEqual(saved)
  expect(other.save()).toEqual(bytes)
  expect(pdf.textBoxes()).toEqual([])
  const second = done(reopened.edit('editor', shelfContext()))
  const request = { revision: 0, id: story.id, text: 'Proof' }
  expect(second.setTextBox(request)).toBe(1)
  expect(second.setTextBox({ ...request, text: 'Stale' })).toHaveProperty('refused', 'changed_since')
  expect(second.setTextBox(request)).toBe(1)
  const copy = done(openPdf(done(second.save()), face))
  expect(copy.bookmarks()).toEqual(reopened.bookmarks())
  expect(copy.textBoxes()[0]).toMatchObject({ id: story.id, text: 'Proof', box })
  expect(copy.search({ query: 'D\\E' })).toEqual([])
  expect(JSON.stringify(done(copy.render({ page: 2 })).drawing.instructions)).toContain('Proof')
  expect(second.undo()).toBe(2)
  expect(second.save()).toEqual(saved)
})
it('L09 refuses malformed story placement, shared streams and writing over existing PDF content [cap:PD-08]', () => {
  for (const kind of ['mismatch', 'shared'] as const) expect(openPdf(plan(kind))).toHaveProperty('refused')
  const reader = done(physicalPage(1, false, true)), editor = done(reader.edit('editor', shelfContext()))
  expect(editor.setTextBox({ ...insert, page: 1 })).toHaveProperty('refused', 'unsupported')
  expect(editor.setTextBox(insert)).toBe(1)
  const copy = done(openPdf(done(editor.save()), face))
  expect(copy.bookmarks()).toEqual(reader.bookmarks())
  expect(copy.render({ page: 1 })).toEqual(reader.render({ page: 1 }))
})
it('L09 rejects overflows by a single glyph or point and preserves history on a refused insertion [cap:PD-08]', () => {
  const bytes = plan(), draft = done(done(openPdf(bytes)).edit('editor', shelfContext()))
  for (const change of [{ text: 'ABCDEF' }, { text: 'A\nB\nC' }, { text: ' ' }, { text: '欄' }, { size: 0 }, { page: 3 }, { box: { ...box, height: 21 } }, { box: { ...box, x: 171 } }]) {
    expect(draft.setTextBox({ ...insert, ...change })).toHaveProperty('refused')
    expect(draft.save()).toEqual(bytes)
  }
  expect(draft.setTextBox(insert)).toBe(1)
  expect(draft.undo()).toBe(2)
  expect(draft.setTextBox({ revision: 2, id: 'p_9g0R', text: 'Bad' })).toHaveProperty('refused', 'deleted')
  expect(draft.redo()).toBe(3)
  expect(draft.textBoxes()[0]?.text).toBe(insert.text)
})
