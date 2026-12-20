import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'

function accept<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function edit(bytes: Uint8Array) {
  return accept(accept(openPdf(bytes)).edit('editor', shelfContext()))
}

function altered(before: string, after: string): Uint8Array {
  const source = String.fromCharCode(...pageBytes(1, false, true, true))
  expect(source).toContain(before)
  return Uint8Array.from(source.replace(before, after.padEnd(before.length)), (c) => c.charCodeAt(0))
}

it('L09 clears interleaved bookmarks without leaving title bytes or moving the following link [cap:PD-05] [cap:PD-06]', () => {
  const original = pageBytes(1, false, true, true)
  const draft = edit(original), links = draft.links()
  expect(draft.setBookmarks({ revision: 0, entries: [] })).toBe(1)
  const cleared = accept(draft.save()), text = String.fromCharCode(...cleared)
  expect(text).not.toContain('Part')
  expect(text).toContain('0000000006 65535 f \n')
  expect(text).toContain('0000000007 00001 f \n0000000000 00001 f \n')
  expect(draft.undo()).toBe(2)
  expect(draft.save()).toEqual(original)
  expect(draft.redo()).toBe(3)
  expect(draft.save()).toEqual(cleared)
  const next = edit(cleared)
  expect(next.bookmarks()).toEqual([])
  expect(next.links()).toEqual(links)
  const entries = [{ title: 'New', page: 2, depth: 0 }]
  expect(next.setBookmarks({ revision: 0, entries })).toBe(1)
  expect(next.setLinkTarget({ revision: 1, id: 'l_8g0R', target: 1 })).toBe(2)
  const saved = accept(next.save()), reopened = edit(saved)
  expect(reopened.bookmarks()).toEqual(entries)
  expect(reopened.links()).toEqual(links.map((item) => ({ ...item, target: 1 })))
  expect(String.fromCharCode(...saved)).toContain('0000000007 00001 f \n0000000000 00001 f \n')
})

it('L09 refuses a retained page reference to a discarded bookmark object [cap:PD-05]', () => {
  const file = accept(openPdf(altered('/Resources << >>', '/Extra [7 0 R]')))
  expect(file.edit('editor', shelfContext())).toHaveProperty('refused', 'unsupported')
})

it('L09 rejects a duplicate free entry covering a live PDF object [cap:PD-05]', () => {
  const file = altered('trailer\n', '8 1\n0000000000 00001 f \ntrailer\n')
  expect(openPdf(file)).toHaveProperty('refused', 'invalid')
})
