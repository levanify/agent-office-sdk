import { Result, Schema } from 'effect'
import { readAs, isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import * as sdk from '../public.ts'
import { physicalPage } from './physical-page.cases.ts'

function accept<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}

it('L09 discovers and runs a revision-bound PDF outline example with reversible saved results [cap:CMD-PDF-SET-BOOKMARKS]', () => {
  const document = accept(physicalPage(1))
  expect(Object.keys(sdk)).toContain('pdf')
  const operation = sdk.pdf.edits.find((one) => one.name === 'setBookmarks')
  expect(operation).toMatchObject({ role: 'editor', version: 1 })
  if (operation === undefined) throw new Error('No bookmark operation')
  expect(Result.isSuccess(readAs(operation.input, { entries: [] }))).toBe(false)
  expect(Result.isSuccess(readAs(operation.input, { ...operation.example, extra: true }))).toBe(false)
  expect(document.edit('viewer', shelfContext())).toHaveProperty('refused', 'not_allowed')
  const draft = accept(document.edit('editor', shelfContext()))
  const request = Schema.decodeUnknownSync(operation.input)(operation.example)
  expect(draft.setBookmarks(request)).toBe(1)
  expect(draft.setBookmarks(request)).toBe(1)
  expect(draft.setBookmarks({ revision: 0, entries: [] })).toHaveProperty('refused', 'changed_since')
  const saved = accept(draft.save())
  expect(accept(sdk.openPdf(saved)).bookmarks()).toEqual([{ title: 'Introduction', page: 1, depth: 0 }])
  expect(draft.undo()).toBe(2)
  expect(draft.bookmarks()).toEqual([])
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})

it('L09 discovers and runs a PDF link example without displacing its source [cap:CMD-PDF-SET-LINK-TARGET]', () => {
  const document = accept(physicalPage(1, false, true, true))
  expect(Object.keys(sdk)).toContain('pdf')
  const operation = sdk.pdf.edits.find((one) => one.name === 'setLinkTarget')
  expect(operation).toMatchObject({ role: 'editor', version: 1 })
  if (operation === undefined) throw new Error('No link operation')
  const request = Schema.decodeUnknownSync(operation.input)(operation.example)
  expect(Result.isSuccess(readAs(operation.input, { id: request.id, target: 1 }))).toBe(false)
  expect(Result.isSuccess(readAs(operation.input, { ...request, extra: true }))).toBe(false)
  expect(document.edit('viewer', shelfContext())).toHaveProperty('refused', 'not_allowed')
  const draft = accept(document.edit('editor', shelfContext()))
  const link = { id: 'l_8g0R', page: 1, target: 2, rect: [10, 30, 50, 60] }
  expect(draft.links()).toEqual([link])
  expect(draft.setLinkTarget(request)).toBe(1)
  expect(draft.setLinkTarget(request)).toBe(1)
  expect(draft.setLinkTarget({ ...request, target: 2 })).toHaveProperty('refused', 'changed_since')
  const saved = accept(draft.save()),
    reopened = accept(sdk.openPdf(saved))
  expect(reopened.links()).toEqual([{ ...link, target: 1 }])
  expect(reopened.bookmarks()).toEqual(document.bookmarks())
  expect(draft.undo()).toBe(2)
  expect(draft.links()).toEqual([link])
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})
