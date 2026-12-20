import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { importSample } from './imported-text.cases.ts'
import { physicalPage } from './physical-page.cases.ts'
import { plan } from './positioned-text.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const request = { runId: 'r_5g0R', revision: 0, start: 0, end: 6, replacement: 'AFTER!' }

it('L09 identifies imported adjacent PDF strings by stream identity and rewrites their original bytes [cap:PD-11]', () => {
  const bytes = importSample(), pdf = done(openPdf(bytes))
  expect(pdf.edit('viewer', shelfContext())).toHaveProperty('refused', 'not_allowed')
  const draft = done(pdf.edit('editor', shelfContext())), other = done(pdf.edit('editor', shelfContext()))
  expect(draft.editableText?.()).toEqual([{ runId: request.runId, page: 1, text: 'BEFORE', font: 'Courier', size: 10 }])
  expect(draft.editText(request)).toBe(1)
  expect(draft.editText(request)).toBe(1)
  expect(draft.editText({ ...request, replacement: 'OTHER!' })).toHaveProperty('refused', 'changed_since')
  const saved = done(draft.save()), raw = new TextDecoder().decode(saved)
  expect(raw).toContain('BT /F1 10 Tf 20 40 Td (AFT) Tj (ER!) Tj ET')
  expect(raw).not.toContain('BEF')
  expect(raw).not.toContain('ORE')
  const copy = done(openPdf(saved))
  expect(copy.search({ query: 'BEFORE' })).toEqual([])
  expect(done(copy.search({ query: 'AFTER!' }))[0]?.quads).toEqual(done(pdf.search({ query: 'BEFORE' }))[0]?.quads)
  expect(other.save()).toEqual(bytes)
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(bytes)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
  const next = done(copy.edit('editor', shelfContext()))
  expect(next.editableText()[0]).toMatchObject({ runId: request.runId, text: 'AFTER!' })
  expect(next.editText({ ...request, start: 2, end: 5, replacement: '(\\)' })).toBe(1)
  const last = done(openPdf(done(next.save())))
  expect(done(last.search({ query: 'AF(\\)!' }))).toHaveLength(1)
  expect(last.search({ query: 'AFTER!' })).toEqual([])
})
it('L09 checks mapped widths before editing a rotated imported page and keeps its bookmark [cap:PD-11]', () => {
  const pdf = done(physicalPage(1, true, true)), draft = done(pdf.edit('editor', shelfContext()))
  expect(draft.editableText()[0]).toMatchObject({ font: 'Helvetica', text: 'AB' })
  for (const replacement of ['AA', 'BC']) expect(draft.editText({ ...request, end: 2, replacement })).toHaveProperty('refused', 'unsupported')
  expect(draft.editText({ ...request, end: 2, replacement: 'BA' })).toBe(1)
  const copy = done(openPdf(done(draft.save())))
  expect(copy.bookmarks()).toEqual(pdf.bookmarks())
  const old = done(pdf.search({ query: 'AB' }))[0], current = done(copy.search({ query: 'BA' }))[0]
  expect(current?.quads[0]?.slice(0, 2)).toEqual(old?.quads[0]?.slice(0, 2))
  expect(current?.quads[1]?.slice(4, 6)).toEqual(old?.quads[1]?.slice(4, 6))
  expect(copy.search({ query: 'AB' })).toEqual([])
})
it('L09 excludes shared PDF streams, alternate mappings, managed stories and compound content from imported edits [cap:PD-11]', () => {
  for (const bytes of [importSample('shared'), importSample('alias'), importSample('custom'), importSample('layered'), importSample('extra'), plan('written')]) {
    const draft = done(done(openPdf(bytes)).edit('editor', shelfContext()))
    expect(draft.editableText()).toEqual([])
    expect(draft.editText(request)).toHaveProperty('refused')
    expect(draft.save()).toEqual(bytes)
  }
})
it('L09 keeps a pending imported text redo across bad offsets, invalid characters and missing run identities [cap:PD-11]', () => {
  const bytes = importSample(), draft = done(done(openPdf(bytes)).edit('editor', shelfContext()))
  expect(draft.editText(request)).toBe(1)
  expect(draft.undo()).toBe(2)
  for (const change of [{ start: -1 }, { start: 6 }, { end: 7 }, { replacement: 'bad\nxx' }, { replacement: 'short' }, { replacement: '測試文字資料' }, { runId: 'r_4g0R' }]) {
    expect(draft.editText({ ...request, revision: 2, ...change })).toHaveProperty('refused')
    expect(draft.save()).toEqual(bytes)
  }
  expect(draft.redo()).toBe(3)
  expect(draft.editableText()[0]?.text).toBe('AFTER!')
})
