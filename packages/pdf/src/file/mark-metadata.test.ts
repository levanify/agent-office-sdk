import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'
function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
it('L09 preserves both PDF marks alongside a full-width selected page template [cap:PD-26] [cap:CMD-PDF-PAGE-FURNITURE] [cap:PD-27] [cap:CMD-PDF-WATERMARK]', () => {
  const draft = good(good(openPdf(pageBytes(2, true, false, false))).edit('editor', shelfContext()))
  expect(draft.insertPage({ after: null, size: { width: 1000, height: 200 }, rotation: 0, revision: 0 })).toBe(1)
  const index = good(good(openPdf(good(draft.save()))).pageIndex())
  const id = index[0]?.id
  if (id === undefined) throw Error('The new page is missing')
  const header = 'Field '.repeat(20),
    footer = 'Item '.repeat(24)
  expect(draft.pageFurniture({ revision: 1, pages: [id], header, footer, number: { start: 7, padding: 2 } })).toBe(2)
  const back = {
    pages: 'all' as const,
    layer: 'background' as const,
    asset: { text: 'Review' },
    opacity: 0.3,
    revision: 2,
  }
  expect(draft.watermark(back)).toBe(3)
  expect(draft.watermark({ ...back, layer: 'foreground', asset: { text: 'Preview' }, opacity: 0.7, revision: 3 })).toBe(
    4,
  )
  const bytes = good(draft.save())
  const doc = good(openPdf(bytes))
  const pages = good(doc.pageIndex())
  expect(pages[0]?.running).toMatchObject({ header, footer })
  expect(pages[1]?.running).toBeUndefined()
  expect(pages.map((item) => item.watermarks?.length)).toEqual([2, 2, 2])
  expect(good(doc.search({ query: 'AB' }))).toMatchObject([{ page: 2 }])
  const moves = good(doc.edit('editor', shelfContext()))
  expect(moves.movePages({ ids: [id], before: null, revision: 0 })).toBe(1)
  const next = good(openPdf(good(moves.save())))
  expect(good(next.pageIndex())[2]?.running).toMatchObject({ header, footer })
  expect(good(next.search({ query: 'AB' }))).toMatchObject([{ page: 1 }])
  expect(moves.undo()).toBe(2)
  expect(moves.save()).toEqual(bytes)
})
