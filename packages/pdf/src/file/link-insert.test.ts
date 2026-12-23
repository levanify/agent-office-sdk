import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { insertPage, openPdf, openPdfSource, setPdfLink } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'

function accepted<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw Error(item.message)
  return item
}
const blank = { after: null, size: { width: 72, height: 144 }, rotation: 0 } as const
const link = {
  page: 1,
  region: { left: 20, bottom: 30, right: 50, top: 60 },
  destination: { kind: 'named', name: 'Summary', page: 2 },
} as const
it('L09 alternates PDF link creation and page insertion before saving, undoing and redoing both objects [cap:PD-06] [cap:CMD-PDF-SET-PDF-LINK] [cap:PD-19] [cap:CMD-PDF-INSERT-PAGE]', () => {
  const bytes = pageBytes(1, false, false, false)
  const draft = accepted(accepted(openPdf(bytes)).edit('editor', shelfContext()))
  expect(draft.setPdfLink({ ...link, revision: 0 })).toBe(1)
  expect(draft.insertPage({ ...blank, revision: 1 })).toBe(2)
  const first = draft.save()
  expect(isRefusal(first)).toBe(false)
  const copy = accepted(openPdf(accepted(first)))
  expect(accepted(copy.navigate({ page: 1, zoom: 1 })).id).toBe('7 0 R')
  const original = { ...link, id: 'l_6g0R', page: 2, destination: { ...link.destination, page: 3 } }
  expect(copy.pdfLinks()).toEqual([original])
  expect(draft.setPdfLink({ ...link, revision: 2, destination: { kind: 'page', page: 2 } })).toBe(3)
  expect(draft.insertPage({ ...blank, revision: 3 })).toBe(4)
  const output = accepted(draft.save())
  const next = accepted(openPdf(output))
  expect(accepted(next.navigate({ page: 1, zoom: 1 })).id).toBe('9 0 R')
  expect(next.pdfLinks()).toEqual([
    { id: 'l_8g0R', page: 2, region: link.region, destination: { kind: 'page', page: 3 } },
    { ...original, page: 3, destination: { ...link.destination, page: 4 } },
  ])
  expect(draft.undo()).toBe(5)
  expect(draft.undo()).toBe(6)
  expect(draft.save()).toEqual(first)
  expect(draft.undo()).toBe(7)
  expect(draft.undo()).toBe(8)
  expect(draft.save()).toEqual(bytes)
  for (const revision of [9, 10, 11, 12]) expect(draft.redo()).toBe(revision)
  expect(draft.save()).toEqual(output)
})
it('L09 reverses a PDF page insertion after undoing its only link and retains the blank page check [cap:PD-06] [cap:CMD-PDF-SET-PDF-LINK] [cap:PD-19] [cap:CMD-PDF-INSERT-PAGE]', () => {
  const source = accepted(openPdfSource(pageBytes(1, false, false, false)))
  const context = shelfContext()
  const page = accepted(insertPage.prepare(source, blank, context))
  const restorePage = accepted(page.run(source))
  const region = accepted(setPdfLink.prepare(source, { ...link, revision: 1 }, { ...context, baseRevision: 1 }))
  const restoreLink = accepted(region.run(source))
  expect(source.reader.count).toBe(3)
  expect(source.reader.pdfLinks()).toHaveLength(1)
  expect(insertPage.confirm(source, restorePage.recorded)).toHaveProperty('refused', 'unsupported')
  expect(source.reader.count).toBe(3)
  const undo = accepted(setPdfLink.confirm(source, restoreLink.recorded))
  accepted(undo.run(source))
  expect(source.reader.pdfLinks()).toEqual([])
  const reverted = insertPage.confirm(source, restorePage.recorded)
  expect(isRefusal(reverted)).toBe(false)
  accepted(accepted(reverted).run(source))
  expect(accepted(openPdf(source.copy())).count).toBe(2)
})
