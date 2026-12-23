import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'
function good<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
it('L09 refuses a new page too small for running text and renumbers after deletion [cap:PD-26] [cap:CMD-PDF-PAGE-FURNITURE]', () => {
  const source = pageBytes(2, false, false, false)
  const writer = good(good(openPdf(source)).edit('editor', shelfContext()))
  const command = {
    pages: 'all' as const,
    header: 'Audit',
    footer: 'Page {page}/{pages}',
    number: { start: 6, padding: 2 },
    revision: 0,
  }
  expect(writer.pageFurniture({ ...command, header: 'ABC'.repeat(20) })).toHaveProperty('refused', 'invalid')
  expect(writer.save()).toEqual(source)
  expect(writer.pageFurniture(command)).toBe(1)
  const prior = good(writer.save())
  const narrow = { after: null, size: { width: 20, height: 200 }, rotation: 0 as const }
  expect(writer.insertPage({ ...narrow, revision: 1 })).toHaveProperty('refused')
  expect(writer.history().revision).toBe(1)
  expect(writer.editAt(1, [{ edit: 'insertPage', ...narrow }])).toHaveProperty('refused')
  expect(writer.save()).toEqual(prior)
  expect(writer.deletePages({ revision: 1, ids: ['3 0 R'], destinationPolicy: 'reject' })).toBe(2)
  const reopened = good(openPdf(good(writer.save())))
  expect(good(reopened.pageIndex())).toMatchObject([{ id: '4 0 R', running: { footer: 'Page 06/1' } }])
  expect(writer.undo()).toBe(3)
  expect(writer.save()).toEqual(prior)
})
