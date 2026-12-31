import { Result } from 'effect'
import { readAs, isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, pdf } from '../public.ts'
import { importSample } from './imported-text.cases.ts'
import { replacements } from './replace-text.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
function operation(name: string) {
  const match = pdf.edits.find((item) => item.name === name)
  expect(match).toBeDefined()
  if (match === undefined) throw Error('Missing imported text command')
  return match
}
const request = { runId: 'r_5g0R', revision: 0, start: 0, end: 6, replacement: 'AFTER!' }
it('L09 discovers revision-bound imported text edits and rewrites both strings in their source stream [cap:PD-11] [cap:CMD-PDF-EDIT-TEXT]', () => {
  const command = operation('editText')
  expect(Result.isSuccess(readAs(command.input, request))).toBe(true)
  expect(Result.isSuccess(readAs(command.input, { ...request, revision: undefined }))).toBe(false)
  const draft = done(done(openPdf(importSample())).edit('editor', shelfContext()))
  expect(draft.editText(request)).toBe(1)
  expect(draft.editText(request)).toBe(1)
  const saved = done(draft.save())
  expect(new TextDecoder().decode(saved)).toContain('(AFT) Tj (ER!) Tj')
  expect(done(openPdf(saved)).search({ query: 'BEFORE' })).toEqual([])
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(importSample())
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})
it('L09 discovers a reviewed PDF replacement with all hit geometry and rejects a partial review [cap:PD-12] [cap:PD-12-EXT] [cap:CMD-PDF-REPLACE-TEXT]', () => {
  const command = operation('replaceText')
  const draft = done(done(openPdf(replacements())).edit('editor', shelfContext()))
  const review = done(draft.previewReplace({ query: 'AB', replacement: 'CD', policy: 'all' }))
  expect(Result.isSuccess(readAs(command.input, review))).toBe(true)
  expect(Result.isSuccess(readAs(command.input, { ...review, hits: [] }))).toBe(false)
  expect(review.hits).toHaveLength(4)
  expect(draft.replaceText({ ...review, hits: review.hits.slice(1) })).toHaveProperty('refused', 'changed_since')
  expect(draft.replaceText(review)).toBe(1)
  expect(draft.replaceText(review)).toBe(1)
  const saved = done(draft.save())
  expect(done(done(openPdf(saved)).search({ query: 'CD' }))).toHaveLength(4)
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(replacements())
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})
it('L09 excludes an imported PDF run crossing the crop boundary from editing and replacement [cap:PD-11] [cap:PD-12] [cap:PD-12-EXT] [cap:CMD-PDF-EDIT-TEXT] [cap:CMD-PDF-REPLACE-TEXT]', () => {
  const cropped = new TextEncoder().encode(
    new TextDecoder().decode(importSample()).replace('20 40 Td', '80 40 Td').replace('200 100', '100 100'),
  )
  const reader = done(openPdf(cropped))
  expect(reader.search({ query: 'BEFORE' })).toEqual([])
  const draft = done(reader.edit('editor', shelfContext()))
  expect(draft.editableText()).toEqual([])
  expect(draft.editText(request)).toHaveProperty('refused', 'deleted')
  expect(draft.previewReplace({ query: 'ORE', replacement: 'XYZ', policy: 'all' })).toHaveProperty('refused')
  expect(draft.save()).toEqual(cropped)
})
