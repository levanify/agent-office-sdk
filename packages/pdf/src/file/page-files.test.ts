import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, pdf } from '../public.ts'
import { scanBytes } from './insert-image.cases.ts'
import { plan } from './positioned-text.cases.ts'
import { pageBytes } from './physical-page.cases.ts'
interface Input {
  readonly bytes: Uint8Array
  readonly pages?: readonly string[]
}
interface Output {
  readonly bytes: Uint8Array
  readonly lineage: readonly { readonly source: number; readonly page: string }[]
}
interface Jobs {
  readonly name: string
  readonly combine?: (files: readonly Input[]) => Output | Refusal
  readonly split?: (bytes: Uint8Array, partitions: readonly (readonly string[])[]) => readonly Output[] | Refusal
}
const jobs: Jobs = pdf
function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
function pictures() {
  const blank = good(openPdf(plan()))
  const draft = good(blank.edit('editor', { ...shelfContext(), upload: scanBytes }))
  const box = { x: 40, y: 30, width: 60, height: 20 }
  expect(draft.insertImage({ page: 1, box, asset: 'scan', id: 'i_A', revision: 0 })).toBe(1)
  return good(draft.save())
}
it('L09 combines PDF pages with duplicate placement names, cropped artwork and independent destinations [cap:PD-23] [cap:ACTION-DOWNLOAD]', () => {
  expect(jobs).toHaveProperty('combine')
  if (!jobs.combine) throw Error('Missing PDF combination')
  const original = pictures()
  const middle = pageBytes(2, false, true, true)
  const files = [{ bytes: original, pages: ['3 0 R'] }, { bytes: middle }, { bytes: original, pages: ['3 0 R'] }]
  const result = good(jobs.combine(files))
  expect(result.lineage).toEqual([
    { source: 0, page: '3 0 R' },
    { source: 1, page: '3 0 R' },
    { source: 1, page: '4 0 R' },
    { source: 2, page: '3 0 R' },
  ])
  expect(good(jobs.combine(files)).bytes).toEqual(result.bytes)
  const reader = good(openPdf(result.bytes))
  expect(reader.count).toBe(4)
  expect(reader.bookmarks()).toMatchObject([{ page: 2 }])
  expect(reader.links()).toMatchObject([{ page: 2, target: 3 }])
  expect(reader.images().map((item) => item.page)).toEqual([1, 4])
  expect(new Set(reader.images().map((item) => item.id)).size).toBe(2)
  expect(good(reader.render({ page: 1 })).drawing).toMatchObject({ width: 200, height: 100 })
  expect(good(reader.render({ page: 2 })).drawing).toMatchObject({ width: 100, height: 200 })
  expect(good(reader.render({ page: 4 })).media.size).toBe(1)
  expect(jobs.combine([{ bytes: original }, { bytes: middle, pages: ['5 0 R'] }])).toHaveProperty('refused')
  expect(good(openPdf(original)).count).toBe(2)
})
it('L09 splits selected PDF pages into independently readable documents without excluded destinations or content [cap:PD-24] [cap:ACTION-DOWNLOAD]', () => {
  expect(jobs).toHaveProperty('split')
  if (!jobs.split) throw Error('Missing PDF splitting')
  const bytes = pageBytes(2, false, true, true)
  const outputs = good(jobs.split(bytes, [['4 0 R'], ['3 0 R']]))
  expect(outputs).toHaveLength(2)
  const [a, b] = outputs
  if (!a || !b) throw Error('Missing PDF partition')
  const empty = good(openPdf(a.bytes)),
    art = good(openPdf(b.bytes))
  expect(empty.count).toBe(1)
  expect(empty.bookmarks()).toEqual([])
  expect(Buffer.from(a.bytes).toString('latin1')).not.toContain('20 10 re f')
  expect(art.count).toBe(1)
  expect(art.bookmarks()).toMatchObject([{ page: 1 }])
  expect(art.links()).toEqual([])
  expect(Buffer.from(b.bytes).toString('latin1')).toContain('20 10 re f')
  expect(good(art.render({ page: 1 })).drawing).toMatchObject({ width: 100, height: 200 })
  expect(jobs.split(bytes, [['3 0 R'], ['3 0 R']])).toHaveProperty('refused', 'invalid')
  expect(jobs.split(bytes, [['3 0 R'], ['99 0 R']])).toHaveProperty('refused')
  expect(good(openPdf(bytes)).links()).toMatchObject([{ page: 1, target: 2 }])
})
