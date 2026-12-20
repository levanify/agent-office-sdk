import { isRefusal } from '@office/core'
import { openPdf } from '../public.ts'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { physicalPage } from './physical-page.cases.ts'

it('L09 imports an escaped literal outline title and preserves it on a page change [cap:PD-05]', () => {
  const pdf = physicalPage(1, false, true), title = 'Part (A) \\ notes'
  expect(isRefusal(pdf) ? pdf : pdf.bookmarks()).toEqual([{ title, page: 1, depth: 0 }])
  if (isRefusal(pdf)) throw new Error(pdf.message)
  const draft = pdf.edit('editor', shelfContext())
  if (isRefusal(draft)) throw new Error(draft.message)
  const entries = [{ title, page: 2, depth: 0 }]
  expect(draft.setBookmarks({ revision: 0, entries })).toBe(1)
  const bytes = draft.save()
  if (isRefusal(bytes)) throw new Error(bytes.message)
  const reopened = openPdf(bytes)
  expect(isRefusal(reopened) ? reopened : reopened.bookmarks()).toEqual(entries)
})
