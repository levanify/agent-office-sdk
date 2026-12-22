import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'
import { scanBytes } from './insert-image.cases.ts'
import { plan } from './positioned-text.cases.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
it('A08 rotates a PDF image and adds a bookmark as one change or refuses both [cap:PD-16] [cap:CMD-PDF-IMAGE-ROTATION]', () => {
  const draft = done(done(openPdf(plan())).edit('editor', { ...shelfContext(), upload: scanBytes }))
  expect(
    draft.insertImage({ id: 'i_A', page: 1, asset: 'scan', box: { x: 40, y: 30, width: 20, height: 40 }, revision: 0 }),
  ).toBe(1)
  const bytes = done(draft.save())
  const mark = { edit: 'setBookmarks', entries: [{ title: 'Scan', page: 1, depth: 0 }] } as const
  const turn = { edit: 'imageRotation', object: 'i_A', angle: 40, origin: 'center' } as const
  expect(draft.editAt(1, [mark, turn])).toBe(2)
  const saved = done(draft.save())
  expect(done(openPdf(saved)).images()[0]).toMatchObject({ angle: 40 })
  expect(draft.bookmarks()).toEqual(mark.entries)
  expect(draft.undo()).toBe(3)
  expect(draft.save()).toEqual(bytes)
  expect(draft.editAt(3, [turn, { ...turn, object: 'i_B' }, mark])).toHaveProperty('refused', 'deleted')
  expect(draft.save()).toEqual(bytes)
  expect(draft.redo()).toBe(4)
  expect(draft.save()).toEqual(saved)
})
