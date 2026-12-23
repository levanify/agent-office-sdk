import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
it('A08 targets the newly inserted PDF page in the same atomic edit as its bookmark [cap:PD-19] [cap:CMD-PDF-INSERT-PAGE]', () => {
  const bytes = pageBytes(1, false, true, true)
  const draft = done(done(openPdf(bytes)).edit('editor', shelfContext()))
  const insert = { edit: 'insertPage', after: '3 0 R', size: { width: 300, height: 200 }, rotation: 0 } as const
  const mark = { edit: 'setBookmarks', entries: [{ title: 'New', page: 2, depth: 0 }] } as const
  expect(draft.editAt(0, [insert, mark])).toBe(1)
  const saved = done(draft.save())
  const copy = done(openPdf(saved))
  expect(copy.bookmarks()).toEqual(mark.entries)
  expect(done(copy.navigate({ page: 2, zoom: 1 })).id).toBe('9 0 R')
  expect(draft.editAt(1, [insert, { ...mark, entries: [{ title: 'Invalid', page: 99, depth: 0 }] }])).toHaveProperty(
    'refused',
  )
  expect(draft.save()).toEqual(saved)
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(bytes)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})
