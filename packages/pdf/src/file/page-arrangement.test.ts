import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, type PdfReader, type PdfDraft } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'

function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
const original = () => pageBytes(2, false, true, true)
interface Indexed extends PdfReader {
  readonly pageIndex: () => readonly { readonly id: string; readonly angle: number }[] | Refusal
}
interface Selection {
  readonly ids: readonly string[]
  readonly revision: number
}
interface Writer extends PdfDraft {
  readonly rotatePages: (input: Selection & { readonly angle: 0 | 90 | 180 | 270 }) => number | Refusal
  readonly movePages: (input: Selection & { readonly before: string | null }) => number | Refusal
  readonly deletePages: (
    input: Selection & { readonly destinationPolicy: 'reject' | { readonly redirect: string } },
  ) => number | Refusal
}
const editor = (): Writer => good(good(openPdf(original())).edit('editor', shelfContext()))

it('L09 indexes effective crops and incoming references before a PDF page change [cap:PD-20] [cap:PD-21] [cap:PD-22]', () => {
  const reader: Indexed = good(openPdf(original()))
  expect(reader).toHaveProperty('pageIndex')
  expect(good(reader.pageIndex())).toEqual([
    {
      id: '3 0 R',
      page: 1,
      angle: 90,
      crop: [10, 20, 110, 70],
      unit: 2,
      bookmarks: [1],
      links: [],
      destinations: [],
      fields: 'none',
    },
    {
      id: '4 0 R',
      page: 2,
      angle: 0,
      crop: [0, 0, 200, 100],
      unit: 1,
      bookmarks: [],
      links: ['l_8g0R'],
      destinations: [],
      fields: 'none',
    },
  ])
})

it('L09 turns selected PDF leaves without rotating the crop or annotation coordinates twice [cap:PD-22] [cap:CMD-PDF-ROTATE-PAGES]', () => {
  const draft = editor()
  expect(draft).toHaveProperty('rotatePages')
  const turn = { revision: 0, ids: ['3 0 R'], angle: 180 } as const
  expect(draft.rotatePages(turn)).toBe(1)
  expect(draft.rotatePages(turn)).toBe(1)
  expect(draft.rotatePages({ ...turn, angle: 0 })).toHaveProperty('refused', 'changed_since')
  const saved = good(draft.save())
  const copy: Indexed = good(openPdf(saved))
  expect(good(copy.pageIndex()).map((p) => p.angle)).toEqual([180, 0])
  expect(good(copy.render({ page: 1 }))).toMatchObject({
    id: '3 0 R',
    matrix: [-2, 0, 0, 2, 220, -40],
    drawing: { width: 200, height: 100 },
  })
  expect(copy.links()).toEqual(good(openPdf(original())).links())
  expect(copy.bookmarks()).toEqual(good(openPdf(original())).bookmarks())
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(original())
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})

it('L09 reorders PDF pages while keeping bookmark, source and destination identities [cap:PD-21] [cap:CMD-PDF-MOVE-PAGES]', () => {
  const draft = editor()
  expect(draft).toHaveProperty('movePages')
  const move = { revision: 0, ids: ['4 0 R'], before: '3 0 R' }
  expect(draft.movePages(move)).toBe(1)
  expect(draft.movePages(move)).toBe(1)
  expect(draft.links()).toMatchObject([{ page: 2, target: 1 }])
  expect(draft.bookmarks()).toMatchObject([{ page: 2 }])
  const saved = good(draft.save())
  const copy: Indexed = good(openPdf(saved))
  expect(good(copy.pageIndex()).map((p) => p.id)).toEqual(['4 0 R', '3 0 R'])
  expect(copy.links()).toEqual(draft.links())
  expect(copy.bookmarks()).toEqual(draft.bookmarks())
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(original())
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})

it('L09 refuses a broken PDF destination until the editor supplies a surviving page [cap:PD-20] [cap:CMD-PDF-DELETE-PAGES]', () => {
  const draft = editor()
  expect(draft).toHaveProperty('deletePages')
  const removal = { revision: 0, ids: ['4 0 R'], destinationPolicy: 'reject' } as const
  expect(draft.deletePages(removal)).toHaveProperty('refused', 'invalid')
  expect(draft.save()).toEqual(original())
  const redirect = { ...removal, destinationPolicy: { redirect: '3 0 R' } }
  expect(draft.deletePages(redirect)).toBe(1)
  expect(draft.deletePages(redirect)).toBe(1)
  expect(draft.links()).toMatchObject([{ page: 1, target: 1 }])
  const saved = good(draft.save())
  const copy: Indexed = good(openPdf(saved))
  expect(copy.count).toBe(1)
  expect(good(copy.pageIndex())[0]).toMatchObject({ id: '3 0 R', links: ['l_8g0R'] })
  expect(copy.links()).toEqual(draft.links())
  expect(copy.bookmarks()).toEqual(draft.bookmarks())
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(original())
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(saved)
})
