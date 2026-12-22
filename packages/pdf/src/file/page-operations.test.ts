import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'

function good<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
it('A08 arranges inserted PDF pages atomically and refuses late invalid edits without affecting redo [cap:PD-20] [cap:PD-21] [cap:PD-22] [cap:CMD-PDF-ROTATE-PAGES] [cap:CMD-PDF-MOVE-PAGES] [cap:CMD-PDF-DELETE-PAGES]', () => {
  const original = pageBytes(2, false, true, true)
  const draft = good(good(openPdf(original)).edit('editor', shelfContext()))
  const insert = { edit: 'insertPage', after: '3 0 R', size: { width: 300, height: 200 }, rotation: 0 } as const
  const rotate = { edit: 'rotatePages', ids: ['9 0 R', '3 0 R'], angle: 270 } as const
  const move = { edit: 'movePages', ids: ['9 0 R', '3 0 R'], before: null } as const
  const remove = { edit: 'deletePages', ids: ['4 0 R'], destinationPolicy: { redirect: '9 0 R' } } as const
  const operations = [insert, rotate, move, remove]
  expect(draft.editAt(0, operations)).toBe(1)
  const changed = good(draft.save())
  expect(draft.editAt(0, operations)).toBe(1)
  const reader = good(openPdf(changed))
  expect(good(reader.pageIndex()).map(({ id, angle }) => [id, angle])).toEqual([
    ['9 0 R', 270],
    ['3 0 R', 270],
  ])
  expect(reader.links()).toMatchObject([{ page: 2, target: 1 }])
  expect(reader.bookmarks()).toMatchObject([{ page: 2 }])
  const undo = draft.history().undo
  if (undo === null) throw Error('Missing page undo')
  const step = { revision: 1, direction: 'undo', change: undo.change } as const
  expect(draft.historyStep(step)).toBe(2)
  expect(draft.historyStep(step)).toBe(2)
  expect(draft.save()).toEqual(original)
  expect(draft.editAt(2, [...operations, { ...rotate, ids: ['4 0 R'] }])).toHaveProperty('refused', 'deleted')
  expect(draft.history().revision).toBe(2)
  expect(draft.save()).toEqual(original)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(changed)
})
it('L09 repairs a named destination when removing its page and undoes both changes independently [cap:PD-20] [cap:CMD-PDF-DELETE-PAGES]', () => {
  const original = pageBytes(2, false, false, false)
  const draft = good(good(openPdf(original)).edit('editor', shelfContext()))
  const link = {
    revision: 0,
    page: 1,
    region: { left: 20, bottom: 30, right: 50, top: 60 },
    destination: { kind: 'named', name: 'Summary', page: 2 },
  } as const
  expect(draft.setPdfLink(link)).toBe(1)
  const linked = good(draft.save())
  const reader = good(openPdf(linked))
  expect(good(reader.pageIndex())[1]).toMatchObject({ destinations: ['Summary'], links: [draft.pdfLinks()[0]?.id] })
  const remove = { revision: 1, ids: ['4 0 R'], destinationPolicy: 'reject' } as const
  expect(draft.deletePages(remove)).toHaveProperty('refused', 'invalid')
  expect(draft.deletePages({ ...remove, destinationPolicy: { redirect: '3 0 R' } })).toBe(2)
  const saved = good(openPdf(good(draft.save())))
  expect(saved.namedDestinations()).toEqual([{ name: 'Summary', page: 1 }])
  expect(saved.pdfLinks()).toMatchObject([
    { page: 1, region: link.region, destination: { ...link.destination, page: 1 } },
  ])
  expect(draft.undo()).toBe(3)
  expect(draft.save()).toEqual(linked)
  expect(draft.undo()).toBe(4)
  expect(draft.save()).toEqual(original)
})
